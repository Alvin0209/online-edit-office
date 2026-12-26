import {
  type DocPageSetup,
  type DocType,
  type SheetChartConfig,
  type SheetSnapshotView,
  type SlideChartData,
  type SlideElementData,
  type SlidePageData,
  type SlideParagraph,
  type SlideShapeKind,
  type SlideTableBorderSide,
  type WorkbookSnapshotView,
  applyDrawingMlFillShade,
  colIndexToLetters,
  composeMetricSlideFontFamily,
  evaluatePresetGeometry,
} from '@online-office/shared-schema';
import type {
  PrintMarginPreset,
  PrintOrientation,
  PrintPageNumberFormat,
  PrintPaperSize,
  PrintPdfRenderOptions,
} from '../apiTypes';
import { CHART_PALETTES, resolveChartDataset } from '../components/sheetChartData';

export type UniverWorkbookSnapshot = WorkbookSnapshotView;
export type ExcelPrintFitMode = 'none' | 'fit-width' | 'fit-page';
export type PptPrintLayout = '1-slide' | '2-handout' | '4-handout' | 'notes';

export interface PrintSettings {
  paperSize: PrintPaperSize;
  orientation: PrintOrientation;
  margins: PrintMarginPreset;
  scale: number; // 0.5 - 1.5
  printBackground: boolean;
  showHeaderFooter: boolean;
  headerText: string;
  footerText: string;
  pageNumberFormat: PrintPageNumberFormat;
  pageRangeMode: 'all' | 'custom';
  pageRanges: string;
  watermarkText: string;
  // Excel specific
  excelScope: 'active' | 'all';
  excelFitMode: ExcelPrintFitMode;
  excelShowGridlines: boolean;
  excelRepeatHeaders: boolean;
  excelShowRowColHeaders: boolean;
  // PPT specific
  pptLayout: PptPrintLayout;
  pptShowSlideNumber: boolean;
  // PDF specific
  pdfIncludeAnnotations: boolean;
}

export type PrintDocumentSource =
  | {
      docType: 'doc';
      docTitle: string;
      editorHtml: string;
      pageSetup?: DocPageSetup;
    }
  | {
      docType: 'sheet';
      docTitle: string;
      snapshot: WorkbookSnapshotView;
      activeSheetId: string;
    }
  | {
      docType: 'slide';
      docTitle: string;
      slides: SlidePageData[];
    }
  | {
      docType: 'pdf';
      docTitle: string;
      buildPdfBytes: (includeAnnotations: boolean) => Promise<Uint8Array>;
      hasAnnotations: boolean;
    };

export const PAPER_MM: Record<PrintPaperSize, { width: number; height: number; label: string }> = {
  A4: { width: 210, height: 297, label: 'A4 (210 × 297 mm)' },
  A3: { width: 297, height: 420, label: 'A3 (297 × 420 mm)' },
  Letter: { width: 215.9, height: 279.4, label: 'Letter (216 × 279 mm)' },
  B5: { width: 176, height: 250, label: 'B5 (176 × 250 mm)' },
};

const MARGIN_MM: Record<
  PrintMarginPreset,
  { top: number; right: number; bottom: number; left: number; label: string }
> = {
  normal: { top: 20, right: 20, bottom: 20, left: 20, label: '常规边距' },
  narrow: { top: 10, right: 10, bottom: 10, left: 10, label: '窄边距' },
  wide: { top: 25, right: 32, bottom: 25, left: 32, label: '宽边距' },
  none: { top: 0, right: 0, bottom: 0, left: 0, label: '无边距' },
};

const PRINT_FONT_STACK =
  '"Microsoft YaHei", "PingFang SC", "Hiragino Sans GB", "Noto Sans CJK SC", "Segoe UI", -apple-system, BlinkMacSystemFont, Arial, sans-serif';

const SLIDE_CHART_PALETTE = [
  '#2563EB',
  '#0891B2',
  '#EA580C',
  '#059669',
  '#7C3AED',
  '#D97706',
  '#0EA5E9',
  '#EC4899',
];

const CSS_NATIVE_PRESETS = new Set(['rect', 'roundRect', 'ellipse']);
const TEXT_RECT_INSET_PRESET_RE = /callout|cloud|ribbon|foldedCorner|star|burst|scroll|banner|heart|sun|moon/i;
const POLYGON_SHAPES = new Set<SlideShapeKind>([
  'triangle',
  'diamond',
  'hexagon',
  'octagon',
  'plus',
  'star5',
  'rightArrow',
  'leftArrow',
  'upArrow',
  'downArrow',
  'chevron',
  'pentagon',
  'parallelogram',
]);

const MAX_INLINE_IMAGES = 24;
const MAX_INLINE_IMAGE_BYTES = 3 * 1024 * 1024;
const MAX_SHEET_PRINT_ROWS = 2000;
const MAX_SHEET_PRINT_COLS = 80;

export function getPaperDimensionsMm(
  paperSize: PrintPaperSize,
  orientation: PrintOrientation,
): { width: number; height: number } {
  const base = PAPER_MM[paperSize] ?? PAPER_MM.A4;
  return orientation === 'landscape'
    ? { width: base.height, height: base.width }
    : { width: base.width, height: base.height };
}

export function getMarginMm(preset: PrintMarginPreset): {
  top: number;
  right: number;
  bottom: number;
  left: number;
} {
  return MARGIN_MM[preset] ?? MARGIN_MM.normal;
}

/**
 * Exact mirror of backend `resolveMarginsInches` (in mm) so server Chromium PDF
 * page-box dimensions (PPT layouts & Excel fit-to-page) never overflow by even 1px.
 */
function getServerMarginMm(
  preset: PrintMarginPreset,
  showHeaderFooter: boolean,
): { top: number; right: number; bottom: number; left: number } {
  const inToMm = (inches: number) => inches * 25.4;
  switch (preset) {
    case 'narrow': {
      const v = inToMm(showHeaderFooter ? 0.58 : 0.5);
      const h = inToMm(0.45);
      return { top: v, right: h, bottom: v, left: h };
    }
    case 'wide':
      return {
        top: inToMm(0.95),
        right: inToMm(1.15),
        bottom: inToMm(0.95),
        left: inToMm(1.15),
      };
    case 'none': {
      const v = inToMm(showHeaderFooter ? 0.45 : 0);
      return { top: v, right: 0, bottom: v, left: 0 };
    }
    case 'normal':
    default:
      return {
        top: inToMm(0.78),
        right: inToMm(0.75),
        bottom: inToMm(0.78),
        left: inToMm(0.75),
      };
  }
}

function mmToPx(mm: number): number {
  return (mm / 25.4) * 96;
}

function clampScale(scale: number): number {
  if (!Number.isFinite(scale)) return 1;
  return Math.max(0.5, Math.min(1.5, Math.round(scale * 100) / 100));
}

function escapeHtml(raw: string): string {
  return raw
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function sanitizePageRanges(raw: string): string | undefined {
  const cleaned = raw
    .replace(/[，、；;]/g, ',')
    .replace(/\s+/g, '')
    .trim();
  if (!cleaned) return undefined;
  const parts = cleaned.split(',').filter(Boolean);
  const validParts: string[] = [];
  for (const part of parts) {
    if (/^\d+$/.test(part) && Number(part) >= 1) {
      validParts.push(part);
    } else if (/^\d+-\d+$/.test(part)) {
      const [a, b] = part.split('-').map(Number);
      if (a >= 1 && b >= a) {
        validParts.push(`${a}-${b}`);
      }
    }
  }
  return validParts.length > 0 ? validParts.join(', ') : undefined;
}

export function validatePageRangesInput(raw: string): { valid: boolean; normalized: string } {
  const trimmed = raw.trim();
  if (!trimmed) return { valid: true, normalized: '' };
  const cleaned = trimmed.replace(/[，、；;]/g, ',').replace(/\s+/g, '');
  const tokens = cleaned.split(',').filter(Boolean);
  if (tokens.length === 0) return { valid: false, normalized: '' };
  for (const token of tokens) {
    if (/^\d+$/.test(token)) {
      if (Number(token) < 1) return { valid: false, normalized: '' };
      continue;
    }
    const rangeMatch = /^(\d+)-(\d+)$/.exec(token);
    if (!rangeMatch) return { valid: false, normalized: '' };
    const start = Number(rangeMatch[1]);
    const end = Number(rangeMatch[2]);
    if (start < 1 || end < start) return { valid: false, normalized: '' };
  }
  return { valid: true, normalized: tokens.join(', ') };
}

function detectDocMarginPreset(pageSetup?: DocPageSetup): PrintMarginPreset {
  const explicit = (pageSetup as { marginPreset?: string } | undefined)?.marginPreset;
  if (explicit === 'normal' || explicit === 'narrow' || explicit === 'wide' || explicit === 'none') {
    return explicit;
  }
  const leftPx = pageSetup?.marginLeftPx;
  if (typeof leftPx === 'number' && Number.isFinite(leftPx)) {
    if (leftPx <= 52) return 'narrow';
    if (leftPx >= 96) return 'wide';
  }
  return 'normal';
}

function computeSheetUsedBounds(sh: SheetSnapshotView): { maxR: number; maxC: number } {
  const rowKeys = Object.keys(sh.cellData ?? {})
    .map(Number)
    .filter((n) => Number.isFinite(n) && n >= 0 && n <= MAX_SHEET_PRINT_ROWS);
  let maxR = rowKeys.length > 0 ? Math.max(...rowKeys) : 0;
  let maxC = 0;

  for (const r of rowKeys) {
    const row = sh.cellData[r];
    if (!row) continue;
    for (const cKey of Object.keys(row)) {
      const c = Number(cKey);
      if (Number.isFinite(c) && c >= 0 && c <= MAX_SHEET_PRINT_COLS) {
        const cell = row[c];
        const hasVal =
          cell &&
          ((cell.v !== undefined && cell.v !== null && cell.v !== '') ||
            cell.f !== undefined ||
            cell.p !== undefined ||
            cell.s !== undefined);
        if (hasVal && c > maxC) maxC = c;
      }
    }
  }

  for (const m of sh.mergeData ?? []) {
    if (m.endRow <= MAX_SHEET_PRINT_ROWS && m.endRow > maxR) {
      maxR = m.endRow;
    }
    if (m.endColumn <= MAX_SHEET_PRINT_COLS && m.endColumn > maxC) {
      maxC = m.endColumn;
    }
  }

  return { maxR, maxC };
}

export function getDefaultPrintSettings(source: PrintDocumentSource): PrintSettings {
  const base: PrintSettings = {
    paperSize: 'A4',
    orientation: 'portrait',
    margins: 'normal',
    scale: 1,
    printBackground: true,
    showHeaderFooter: true,
    headerText: source.docTitle || '未命名文档',
    footerText: '',
    pageNumberFormat: 'of-total',
    pageRangeMode: 'all',
    pageRanges: '',
    watermarkText: '',
    excelScope: 'active',
    excelFitMode: 'fit-width',
    excelShowGridlines: true,
    excelRepeatHeaders: true,
    excelShowRowColHeaders: false,
    pptLayout: '1-slide',
    pptShowSlideNumber: true,
    pdfIncludeAnnotations: false,
  };

  if (source.docType === 'doc') {
    const ps = source.pageSetup;
    return {
      ...base,
      paperSize: 'A4',
      orientation: ps?.orientation === 'landscape' ? 'landscape' : 'portrait',
      margins: detectDocMarginPreset(ps),
      headerText: ps?.headerText?.trim() ? ps.headerText : source.docTitle || '未命名文档',
      footerText: ps?.footerText ?? '',
      pageNumberFormat: 'of-total',
      showHeaderFooter: true,
    };
  }

  if (source.docType === 'sheet') {
    const sh =
      source.snapshot.sheets[source.activeSheetId] ??
      source.snapshot.sheets[source.snapshot.sheetOrder[0] ?? ''] ??
      Object.values(source.snapshot.sheets)[0];
    const bounds = sh ? computeSheetUsedBounds(sh) : { maxR: 0, maxC: 0 };
    const explicitOrient = String(sh?.pageSetup?.orientation ?? '');
    const orientation: PrintOrientation =
      explicitOrient === 'landscape' || explicitOrient === 'portrait'
        ? explicitOrient
        : bounds.maxC + 1 >= 7
          ? 'landscape'
          : 'portrait';
    const rawHeader = sh?.headerFooter?.oddHeader;
    const headerText =
      typeof rawHeader === 'string' && rawHeader.trim()
        ? rawHeader.trim()
        : sh
          ? `${source.docTitle || '工作簿'} · ${sh.name}`
          : source.docTitle || '工作簿';

    return {
      ...base,
      paperSize: 'A4',
      orientation,
      margins: 'narrow',
      headerText,
      excelScope: 'active',
      excelFitMode: 'fit-width',
      excelShowGridlines: sh ? sh.showGridlines !== 0 : true,
      excelRepeatHeaders: true,
      excelShowRowColHeaders: false,
    };
  }

  if (source.docType === 'slide') {
    return {
      ...base,
      paperSize: 'A4',
      orientation: 'landscape',
      margins: 'none',
      printBackground: true,
      showHeaderFooter: false,
      pptLayout: '1-slide',
      pptShowSlideNumber: true,
    };
  }

  return {
    ...base,
    paperSize: 'A4',
    orientation: 'portrait',
    margins: 'none',
    showHeaderFooter: false,
    pdfIncludeAnnotations: source.hasAnnotations,
  };
}

export function toServerPdfOptions(
  settings: PrintSettings,
  source: PrintDocumentSource,
): PrintPdfRenderOptions {
  const isFullBleedSlide = source.docType === 'slide' && settings.pptLayout === '1-slide';
  const showHeaderFooter = isFullBleedSlide ? false : settings.showHeaderFooter;
  const pageRanges =
    settings.pageRangeMode === 'custom' ? sanitizePageRanges(settings.pageRanges) : undefined;

  return {
    paperSize: settings.paperSize,
    orientation: settings.orientation,
    margins: isFullBleedSlide ? 'none' : settings.margins,
    scale: isFullBleedSlide ? 1 : clampScale(settings.scale),
    printBackground: isFullBleedSlide ? true : settings.printBackground,
    showHeaderFooter,
    headerText: showHeaderFooter ? settings.headerText : undefined,
    footerText: showHeaderFooter ? settings.footerText : undefined,
    pageNumberFormat: showHeaderFooter ? settings.pageNumberFormat : 'none',
    ...(pageRanges ? { pageRanges } : {}),
    preferCSSPageSize: false,
  };
}

function isSameOriginAssetOrBlob(rawUrl: string): boolean {
  const url = rawUrl.trim();
  if (!url || url.startsWith('data:')) return false;
  if (url.startsWith('blob:')) return true;
  if (url.startsWith('/api/assets/')) return true;
  if (typeof window !== 'undefined') {
    try {
      const parsed = new URL(url, window.location.href);
      if (parsed.origin === window.location.origin && parsed.pathname.startsWith('/api/assets/')) {
        return true;
      }
    } catch {
      return false;
    }
  }
  return false;
}

function blobToDataUrl(blob: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === 'string') {
        resolve(reader.result);
      } else {
        reject(new Error('Failed to encode blob as data URL'));
      }
    };
    reader.onerror = () => reject(reader.error ?? new Error('FileReader error'));
    reader.readAsDataURL(blob);
  });
}

export async function inlineSameOriginImages(html: string): Promise<string> {
  if (!html || typeof fetch === 'undefined' || typeof FileReader === 'undefined') {
    return html;
  }

  const candidateUrls = new Set<string>();

  const imgSrcRe = /<img\b[^>]*?\bsrc=(["'])([^"']+)\1/gi;
  let m: RegExpExecArray | null;
  while ((m = imgSrcRe.exec(html)) !== null) {
    const raw = m[2];
    if (isSameOriginAssetOrBlob(raw)) {
      candidateUrls.add(raw);
      if (candidateUrls.size >= MAX_INLINE_IMAGES) break;
    }
  }

  if (candidateUrls.size < MAX_INLINE_IMAGES) {
    const svgHrefRe = /<image\b[^>]*?\b(?:href|xlink:href)=(["'])([^"']+)\1/gi;
    while ((m = svgHrefRe.exec(html)) !== null) {
      const raw = m[2];
      if (isSameOriginAssetOrBlob(raw)) {
        candidateUrls.add(raw);
        if (candidateUrls.size >= MAX_INLINE_IMAGES) break;
      }
    }
  }

  if (candidateUrls.size < MAX_INLINE_IMAGES) {
    const cssUrlRe = /url\(\s*(["']?)([^"')]+)\1\s*\)/gi;
    while ((m = cssUrlRe.exec(html)) !== null) {
      const raw = m[2];
      if (isSameOriginAssetOrBlob(raw)) {
        candidateUrls.add(raw);
        if (candidateUrls.size >= MAX_INLINE_IMAGES) break;
      }
    }
  }

  if (candidateUrls.size === 0) return html;

  const replacements = new Map<string, string>();
  const urls = Array.from(candidateUrls);

  await Promise.allSettled(
    urls.map(async (rawUrl) => {
      const unescaped = rawUrl.replace(/&amp;/g, '&');
      const res = await fetch(unescaped, { credentials: 'same-origin' });
      if (!res.ok) return;
      const blob = await res.blob();
      if (blob.size === 0 || blob.size > MAX_INLINE_IMAGE_BYTES) return;
      const dataUrl = await blobToDataUrl(blob);
      if (dataUrl.startsWith('data:')) {
        replacements.set(rawUrl, dataUrl);
      }
    }),
  );

  if (replacements.size === 0) return html;

  let output = html;
  for (const [orig, dataUrl] of replacements.entries()) {
    output = output.split(orig).join(dataUrl);
  }
  return output;
}

// ============================================================================
// Shared Watermark, Header/Footer & Document Shell Helpers
// ============================================================================

function buildWatermarkMarkup(watermarkText: string): string {
  const clean = watermarkText.trim();
  if (!clean) return '';
  const escaped = escapeHtml(clean);
  const cells = Array.from({ length: 12 }, () => `<span class="print-wm-item">${escaped}</span>`).join('');
  return `<div class="print-watermark-layer" aria-hidden="true">${cells}</div>`;
}

function buildWatermarkCss(isPreview: boolean): string {
  return `
  .print-watermark-layer {
    position: ${isPreview ? 'absolute' : 'fixed'};
    inset: 0;
    pointer-events: none;
    z-index: 9999;
    overflow: hidden;
    display: grid;
    grid-template-columns: repeat(3, 1fr);
    grid-template-rows: repeat(4, 1fr);
    align-items: center;
    justify-items: center;
    padding: 24px;
  }
  .print-wm-item {
    transform: rotate(-28deg);
    font-size: 22px;
    font-weight: 700;
    letter-spacing: 2px;
    color: rgba(15, 23, 42, 0.075);
    white-space: nowrap;
    user-select: none;
  }`;
}

function formatPreviewPageNumber(format: PrintPageNumberFormat, pageIndex = 1, totalPages = 1): string {
  if (format === 'simple') return `第 ${pageIndex} 页`;
  if (format === 'of-total') return `第 ${pageIndex} 页 / 共 ${totalPages} 页`;
  return '';
}

function buildRunningHeaderFooterCss(): string {
  return `
  .zero-url-frame {
    width: 100%;
    border-collapse: collapse;
    border: none;
  }
  .zero-url-frame > thead > tr > td,
  .zero-url-frame > tfoot > tr > td,
  .zero-url-frame > tbody > tr > td {
    border: none;
    padding: 0;
    background: transparent;
  }
  .zero-url-header-bar {
    display: flex;
    align-items: flex-end;
    justify-content: space-between;
    gap: 12px;
    padding-bottom: 6px;
    margin-bottom: 10px;
    border-bottom: 1px solid #e2e8f0;
    font-size: 9pt;
    color: #64748b;
  }
  .zero-url-footer-bar {
    display: flex;
    align-items: flex-start;
    justify-content: space-between;
    gap: 12px;
    padding-top: 6px;
    margin-top: 10px;
    border-top: 1px solid #e2e8f0;
    font-size: 9pt;
    color: #64748b;
  }`;
}

function buildPreviewDeskCss(paperWmm: number, paperHmm: number): string {
  const paperWpx = Math.round(mmToPx(paperWmm));
  const paperHpx = Math.round(mmToPx(paperHmm));
  return `
  html, body {
    margin: 0;
    padding: 0;
    background: transparent;
    color: #0f172a;
    font-family: ${PRINT_FONT_STACK};
    -webkit-font-smoothing: antialiased;
  }
  .preview-desk {
    display: flex;
    flex-direction: column;
    align-items: center;
    gap: 22px;
    padding: 28px 24px 56px;
    min-height: 100vh;
  }
  .preview-paper-sheet {
    position: relative;
    width: ${paperWpx}px;
    min-height: ${paperHpx}px;
    background: #ffffff;
    color: #0f172a;
    box-shadow: 0 10px 30px rgba(15, 23, 42, 0.16), 0 2px 6px rgba(15, 23, 42, 0.08);
    border-radius: 2px;
    overflow: hidden;
    display: flex;
    flex-direction: column;
  }
  .preview-paper-sheet.is-fixed-page {
    height: ${paperHpx}px;
  }
  .preview-margin-guide {
    position: absolute;
    pointer-events: none;
    border: 1px dashed rgba(148, 163, 184, 0.35);
    z-index: 2;
  }
  .preview-hf-header {
    display: flex;
    align-items: center;
    justify-content: space-between;
    font-size: 11px;
    color: #64748b;
    padding-bottom: 6px;
    margin-bottom: 12px;
    border-bottom: 1px solid #e2e8f0;
    min-height: 22px;
  }
  .preview-hf-footer {
    display: flex;
    align-items: center;
    justify-content: space-between;
    font-size: 11px;
    color: #64748b;
    padding-top: 6px;
    margin-top: auto;
    border-top: 1px solid #e2e8f0;
    min-height: 22px;
  }`;
}

// ============================================================================
// 1. Word Document Builder
// ============================================================================

function cleanEditorHtmlForPrint(rawHtml: string): string {
  return rawHtml
    .replace(/\scontenteditable=(["'])[^"']*\1/gi, '')
    .replace(/\bdoc-search-hit-active\b/g, '')
    .replace(/\bdoc-search-hit\b/g, '');
}

function buildWordTypographyCss(target: 'server-pdf' | 'client-zero-url' | 'preview'): string {
  const pageBreakCss =
    target === 'preview'
      ? `
  .doc-page-break {
    display: flex;
    align-items: center;
    justify-content: center;
    margin: 26px 0;
    border-top: 1.5px dashed #94a3b8;
    position: relative;
  }
  .doc-page-break span {
    position: relative;
    top: -10px;
    background: #ffffff;
    padding: 0 10px;
    font-size: 11px;
    color: #64748b;
  }`
      : `
  .doc-page-break {
    height: 0 !important;
    margin: 0 !important;
    padding: 0 !important;
    border: none !important;
    page-break-after: always;
    break-after: page;
  }
  .doc-page-break span {
    display: none !important;
  }`;

  return `
  .print-doc-content {
    color: #0f172a;
    background: #ffffff;
    font-family: ${PRINT_FONT_STACK};
    font-size: 10.5pt;
    line-height: 1.72;
    overflow-wrap: break-word;
    word-break: break-word;
  }
  .print-doc-content > *:first-child { margin-top: 0; }
  .print-doc-content p { margin: 0 0 0.72em; }
  .print-doc-content h1,
  .print-doc-content h2,
  .print-doc-content h3,
  .print-doc-content h4,
  .print-doc-content h5,
  .print-doc-content h6 {
    color: #0f172a;
    font-weight: 700;
    line-height: 1.35;
    margin: 1.15em 0 0.5em;
    page-break-after: avoid;
    break-after: avoid;
  }
  .print-doc-content h1 { font-size: 20pt; }
  .print-doc-content h2 { font-size: 15.5pt; border-bottom: 1px solid #e2e8f0; padding-bottom: 4px; }
  .print-doc-content h3 { font-size: 13pt; }
  .print-doc-content h4 { font-size: 11.5pt; }
  .print-doc-content h5 { font-size: 10.5pt; }
  .print-doc-content h6 { font-size: 9.5pt; color: #475569; }
  .print-doc-content a,
  .print-doc-content .doc-inline-link {
    color: #1d4ed8;
    text-decoration: underline;
  }
  .print-doc-content ul,
  .print-doc-content ol {
    margin: 0.45em 0 0.75em;
    padding-left: 1.6em;
  }
  .print-doc-content li { margin: 0.22em 0; }
  .print-doc-content li > p { margin: 0.15em 0; }
  .print-doc-content ul[data-type="taskList"] {
    list-style: none;
    padding-left: 4px;
  }
  .print-doc-content ul[data-type="taskList"] li {
    display: flex;
    align-items: flex-start;
    gap: 8px;
  }
  .print-doc-content ul[data-type="taskList"] li > label {
    flex-shrink: 0;
    margin-top: 3px;
  }
  .print-doc-content ul[data-type="taskList"] input[type="checkbox"] {
    width: 13px;
    height: 13px;
    accent-color: #2563eb;
  }
  .print-doc-content blockquote {
    border-left: 3.5px solid #cbd5e1;
    margin: 12px 0;
    padding: 4px 0 4px 14px;
    color: #475569;
    background: #f8fafc;
    border-radius: 0 6px 6px 0;
  }
  .print-doc-content code {
    font-family: "JetBrains Mono", Consolas, Menlo, monospace;
    font-size: 0.9em;
    background: #f1f5f9;
    color: #0f172a;
    padding: 1px 5px;
    border-radius: 4px;
  }
  .print-doc-content pre {
    font-family: "JetBrains Mono", Consolas, Menlo, monospace;
    font-size: 9pt;
    line-height: 1.55;
    background: #f8fafc;
    color: #0f172a;
    border: 1px solid #e2e8f0;
    border-radius: 6px;
    padding: 10px 12px;
    margin: 12px 0;
    white-space: pre-wrap;
    word-break: break-word;
    break-inside: avoid;
  }
  .print-doc-content pre code {
    background: transparent;
    padding: 0;
  }
  .print-doc-content hr {
    border: none;
    border-top: 1px solid #cbd5e1;
    margin: 16px 0;
  }
  .print-doc-content .tableWrapper {
    overflow: visible;
    max-width: 100%;
  }
  .print-doc-content table {
    border-collapse: collapse;
    width: 100%;
    margin: 12px 0;
    font-size: 9.5pt;
  }
  .print-doc-content thead {
    display: table-header-group;
  }
  .print-doc-content tr {
    break-inside: avoid;
    page-break-inside: avoid;
  }
  .print-doc-content th,
  .print-doc-content td {
    border: 1px solid #cbd5e1;
    padding: 6px 9px;
    vertical-align: top;
    text-align: left;
  }
  .print-doc-content th {
    background: #f8fafc;
    font-weight: 600;
    color: #0f172a;
  }
  .print-doc-content figure.doc-image-figure {
    display: flex;
    margin: 12px 0;
    break-inside: avoid;
  }
  .print-doc-content img {
    max-width: 100%;
    height: auto;
    border-radius: 4px;
    break-inside: avoid;
  }
  .print-doc-content .doc-callout {
    border-left: 4px solid #2563eb;
    background: #eff6ff;
    color: #1e293b;
    border-radius: 6px;
    padding: 10px 14px;
    margin: 12px 0;
    break-inside: avoid;
  }
  .print-doc-content .doc-callout > *:last-child { margin-bottom: 0; }
  .print-doc-content .doc-callout-info {
    border-left-color: #2563eb;
    background: #eff6ff;
  }
  .print-doc-content .doc-callout-warning {
    border-left-color: #d97706;
    background: #fffbeb;
  }
  .print-doc-content .doc-callout-success {
    border-left-color: #059669;
    background: #ecfdf5;
  }
  .print-doc-content .doc-callout-danger {
    border-left-color: #dc2626;
    background: #fef2f2;
  }
  ${pageBreakCss}`;
}

function buildWordHtml(
  source: Extract<PrintDocumentSource, { docType: 'doc' }>,
  settings: PrintSettings,
  target: 'server-pdf' | 'client-zero-url' | 'preview',
): string {
  const cleanedBody = cleanEditorHtmlForPrint(source.editorHtml || '<p></p>');
  const paper = getPaperDimensionsMm(settings.paperSize, settings.orientation);
  const margin = getMarginMm(settings.margins);
  const scale = clampScale(settings.scale);
  const bgAdjust = settings.printBackground ? 'exact' : 'economy';
  const watermarkHtml = buildWatermarkMarkup(settings.watermarkText);

  if (target === 'preview') {
    const padTop = Math.round(mmToPx(margin.top));
    const padRight = Math.round(mmToPx(margin.right));
    const padBottom = Math.round(mmToPx(margin.bottom));
    const padLeft = Math.round(mmToPx(margin.left));
    const pageNumText = formatPreviewPageNumber(settings.pageNumberFormat, 1, 1);
    const headerBar = settings.showHeaderFooter
      ? `<div class="preview-hf-header"><span>${escapeHtml(settings.headerText)}</span><span>${escapeHtml(new Date().toLocaleDateString('zh-CN'))}</span></div>`
      : '';
    const footerBar = settings.showHeaderFooter
      ? `<div class="preview-hf-footer"><span>${escapeHtml(settings.footerText)}</span><span>${escapeHtml(pageNumText)}</span></div>`
      : '';
    const marginGuide =
      margin.top > 0 || margin.left > 0
        ? `<div class="preview-margin-guide" style="top:${padTop}px;right:${padRight}px;bottom:${padBottom}px;left:${padLeft}px;"></div>`
        : '';

    return `<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8" />
<title>${escapeHtml(source.docTitle || '文档预览')}</title>
<style>
  * { box-sizing: border-box; }
  ${buildPreviewDeskCss(paper.width, paper.height)}
  ${buildWordTypographyCss('preview')}
  ${buildWatermarkCss(true)}
  ${!settings.printBackground ? '.print-doc-content * { background-color: transparent !important; background-image: none !important; }' : ''}
  .preview-word-inner {
    flex: 1;
    display: flex;
    flex-direction: column;
    padding: ${padTop}px ${padRight}px ${padBottom}px ${padLeft}px;
    position: relative;
    z-index: 1;
  }
  .preview-word-scaled {
    zoom: ${scale};
    flex: 1;
  }
</style>
</head>
<body>
  <div class="preview-desk">
    <div class="preview-paper-sheet">
      ${marginGuide}
      ${watermarkHtml}
      <div class="preview-word-inner">
        ${headerBar}
        <div class="preview-word-scaled">
          <article class="print-doc-content">${cleanedBody}</article>
        </div>
        ${footerBar}
      </div>
    </div>
  </div>
</body>
</html>`;
  }

  if (target === 'client-zero-url') {
    const pageCssSize = `${paper.width}mm ${paper.height}mm`;
    const bodyWrap = settings.showHeaderFooter
      ? `<table class="zero-url-frame">
          <thead><tr><td><div class="zero-url-header-bar"><span>${escapeHtml(settings.headerText)}</span><span>${escapeHtml(new Date().toLocaleDateString('zh-CN'))}</span></div></td></tr></thead>
          <tbody><tr><td><article class="print-doc-content">${cleanedBody}</article></td></tr></tbody>
          ${
            settings.footerText || settings.pageNumberFormat !== 'none'
              ? `<tfoot><tr><td><div class="zero-url-footer-bar"><span>${escapeHtml(settings.footerText)}</span><span>${escapeHtml(settings.pageNumberFormat !== 'none' ? source.docTitle : '')}</span></div></td></tr></tfoot>`
              : ''
          }
        </table>`
      : `<article class="print-doc-content">${cleanedBody}</article>`;

    return `<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8" />
<title>${escapeHtml(source.docTitle || '文档')}</title>
<style>
  @page { size: ${pageCssSize}; margin: 0 !important; }
  * { box-sizing: border-box; }
  html, body {
    margin: 0;
    padding: 0;
    background: #ffffff;
    color: #0f172a;
    -webkit-print-color-adjust: ${bgAdjust};
    print-color-adjust: ${bgAdjust};
  }
  .zero-url-page-shell {
    padding: ${margin.top}mm ${margin.right}mm ${margin.bottom}mm ${margin.left}mm;
    zoom: ${scale};
  }
  ${buildRunningHeaderFooterCss()}
  ${buildWordTypographyCss('client-zero-url')}
  ${buildWatermarkCss(false)}
  ${!settings.printBackground ? '.print-doc-content * { background-color: transparent !important; background-image: none !important; }' : ''}
</style>
</head>
<body>
  ${watermarkHtml}
  <div class="zero-url-page-shell">${bodyWrap}</div>
</body>
</html>`;
  }

  // target === 'server-pdf'
  return `<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8" />
<title>${escapeHtml(source.docTitle || '文档')}</title>
<style>
  * { box-sizing: border-box; }
  html, body {
    margin: 0;
    padding: 0;
    background: #ffffff;
    color: #0f172a;
    -webkit-print-color-adjust: ${bgAdjust};
    print-color-adjust: ${bgAdjust};
  }
  ${buildWordTypographyCss('server-pdf')}
  ${buildWatermarkCss(false)}
  ${!settings.printBackground ? '.print-doc-content * { background-color: transparent !important; background-image: none !important; }' : ''}
</style>
</head>
<body>
  ${watermarkHtml}
  <article class="print-doc-content">${cleanedBody}</article>
</body>
</html>`;
}

// ============================================================================
// 2. Excel Workbook Builder (Cell Styles, Merges, NumFmt, Headers, Vector SVG Charts)
// ============================================================================

function formatExcelNumber(val: number, pattern: string): string {
  if (!Number.isFinite(val)) return String(val);
  const rawPat = pattern.trim();
  if (!rawPat || rawPat === 'General' || rawPat === '@') {
    return Number.isInteger(val) ? String(val) : String(Number(val.toFixed(6)));
  }

  // Handle Excel serial date patterns
  if (/(?:yyyy|yy|mm|dd)/i.test(rawPat) && !/[0#%]/.test(rawPat)) {
    const excelEpochMs = Date.UTC(1899, 11, 30);
    const dt = new Date(excelEpochMs + Math.round(val * 86400_000));
    if (!Number.isNaN(dt.getTime())) {
      const yyyy = String(dt.getUTCFullYear());
      const mm = String(dt.getUTCMonth() + 1).padStart(2, '0');
      const dd = String(dt.getUTCDate()).padStart(2, '0');
      return rawPat.includes('/') ? `${yyyy}/${mm}/${dd}` : `${yyyy}-${mm}-${dd}`;
    }
  }

  const sections = rawPat.split(';');
  const section =
    val < 0 && sections[1]
      ? sections[1]
      : val === 0 && sections[2]
        ? sections[2]
        : sections[0];
  const cleanSection = section
    .replace(/\[[^\]]*\]/g, '')
    .replace(/_./g, '')
    .replace(/\*./g, '')
    .replace(/"([^"]*)"/g, '$1');

  const isPercent = cleanSection.includes('%');
  const useGrouping = cleanSection.includes(',');
  const decimalMatch = /\.([0#?]+)/.exec(cleanSection);
  const decimals = decimalMatch ? decimalMatch[1].length : 0;
  const currencyMatch = /(¥|￥|\$|€|£|RMB|USD|CNY)/.exec(cleanSection);
  const currency = currencyMatch ? currencyMatch[1] : '';
  const parensNeg = val < 0 && cleanSection.includes('(') && cleanSection.includes(')');

  const scaled = isPercent ? val * 100 : val;
  const absScaled = Math.abs(scaled);
  const formattedAbs = absScaled.toLocaleString('zh-CN', {
    useGrouping,
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals > 0 ? decimals : isPercent ? 1 : 4,
  });

  const body = `${currency}${formattedAbs}${isPercent ? '%' : ''}`;
  if (val < 0) {
    return parensNeg ? `(${body})` : `-${body}`;
  }
  return body;
}

function formatExcelCellText(
  cell: SheetSnapshotView['cellData'][number][number] | undefined,
  style: Record<string, unknown> | undefined,
): string {
  if (!cell) return '';
  if (cell.p && typeof (cell.p as { body?: { dataStream?: unknown } }).body?.dataStream === 'string') {
    return String((cell.p as { body: { dataStream: string } }).body.dataStream)
      .replace(/\r\n?$/, '')
      .replace(/\r/g, '\n');
  }
  if (cell.v === undefined || cell.v === null) return '';
  if (typeof cell.v === 'boolean') return cell.v ? 'TRUE' : 'FALSE';
  if (typeof cell.v === 'number') {
    const numObj = style?.n as { pattern?: string } | undefined;
    const pattern = typeof numObj?.pattern === 'string' ? numObj.pattern : '';
    return formatExcelNumber(cell.v, pattern);
  }
  return String(cell.v);
}

function formatCompactChartVal(val: number, isPercent = false): string {
  if (!Number.isFinite(val)) return '0';
  if (isPercent) return `${(val * 100).toFixed(1)}%`;
  const abs = Math.abs(val);
  if (abs >= 1_0000_0000) return `${(val / 1_0000_0000).toFixed(1)}亿`;
  if (abs >= 10_000) return `${(val / 10_000).toFixed(1)}万`;
  return Math.abs(val - Math.round(val)) < 1e-6 ? String(Math.round(val)) : String(Number(val.toFixed(1)));
}

function buildSheetChartSvgHtml(wb: WorkbookSnapshotView, chart: SheetChartConfig): string {
  const dataset = resolveChartDataset(wb, chart);
  const w = Math.max(420, Math.min(680, Math.round(chart.w || 520)));
  const h = Math.max(240, Math.min(380, Math.round(chart.h || 300)));
  const palette = CHART_PALETTES[chart.palette ?? 'business'] ?? CHART_PALETTES.business;
  const title = escapeHtml(chart.title || '数据图表');
  const subtitle = chart.subtitle ? escapeHtml(chart.subtitle) : '';

  if (dataset.series.length === 0 || dataset.categories.length === 0) {
    return '';
  }

  const titleH = subtitle ? 44 : 28;
  const legendH = chart.showLegend !== false && dataset.series.length > 0 ? 22 : 0;
  const padL = 52;
  const padR = 20;
  const padT = titleH + 8;
  const padB = 34 + legendH;
  const plotW = Math.max(80, w - padL - padR);
  const plotH = Math.max(60, h - padT - padB);

  const parts: string[] = [];
  parts.push(
    `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}" style="display:block;max-width:100%;height:auto;font-family:${escapeHtml(PRINT_FONT_STACK)};">`,
  );
  parts.push(`<rect x="0" y="0" width="${w}" height="${h}" rx="6" fill="#ffffff" stroke="#e2e8f0" stroke-width="1"/>`);
  parts.push(
    `<text x="16" y="22" font-size="13" font-weight="700" fill="#0f172a">${title}</text>`,
  );
  if (subtitle) {
    parts.push(`<text x="16" y="38" font-size="10.5" fill="#64748b">${subtitle}</text>`);
  }

  if (chart.chartType === 'pie' || chart.chartType === 'doughnut') {
    const s0 = dataset.series[0];
    const total = s0.values.reduce((acc, v) => acc + Math.max(0, v), 0) || 1;
    const cx = Math.round(w * 0.36);
    const cy = Math.round(padT + (h - padT - 14) / 2);
    const r = Math.max(28, Math.min(cx - 24, (h - padT - 26) / 2));
    const innerR = chart.chartType === 'doughnut' ? r * 0.54 : 0;
    let angle = -Math.PI / 2;

    s0.values.forEach((rawV, idx) => {
      const v = Math.max(0, rawV);
      if (v <= 0) return;
      const frac = v / total;
      const start = angle;
      const end = angle + frac * Math.PI * 2;
      angle = end;
      const color = palette[idx % palette.length];
      let d: string;
      if (frac >= 0.9999) {
        d =
          innerR > 0
            ? `M ${cx - r} ${cy} A ${r} ${r} 0 1 0 ${cx + r} ${cy} A ${r} ${r} 0 1 0 ${cx - r} ${cy} Z M ${cx - innerR} ${cy} A ${innerR} ${innerR} 0 1 1 ${cx + innerR} ${cy} A ${innerR} ${innerR} 0 1 1 ${cx - innerR} ${cy} Z`
            : `M ${cx - r} ${cy} A ${r} ${r} 0 1 0 ${cx + r} ${cy} A ${r} ${r} 0 1 0 ${cx - r} ${cy} Z`;
      } else {
        const large = end - start > Math.PI ? 1 : 0;
        const x1 = cx + Math.cos(start) * r;
        const y1 = cy + Math.sin(start) * r;
        const x2 = cx + Math.cos(end) * r;
        const y2 = cy + Math.sin(end) * r;
        if (innerR > 0) {
          const ix1 = cx + Math.cos(end) * innerR;
          const iy1 = cy + Math.sin(end) * innerR;
          const ix2 = cx + Math.cos(start) * innerR;
          const iy2 = cy + Math.sin(start) * innerR;
          d = `M ${x1.toFixed(1)} ${y1.toFixed(1)} A ${r} ${r} 0 ${large} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} L ${ix1.toFixed(1)} ${iy1.toFixed(1)} A ${innerR} ${innerR} 0 ${large} 0 ${ix2.toFixed(1)} ${iy2.toFixed(1)} Z`;
        } else {
          d = `M ${cx} ${cy} L ${x1.toFixed(1)} ${y1.toFixed(1)} A ${r} ${r} 0 ${large} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} Z`;
        }
      }
      parts.push(`<path d="${d}" fill="${color}" stroke="#ffffff" stroke-width="1.2"/>`);
    });

    if (chart.chartType === 'doughnut') {
      parts.push(
        `<text x="${cx}" y="${cy - 4}" text-anchor="middle" font-size="10" fill="#64748b">合计</text>`,
        `<text x="${cx}" y="${cy + 13}" text-anchor="middle" font-size="12.5" font-weight="700" fill="#0f172a">${escapeHtml(formatCompactChartVal(total, s0.isPercent))}</text>`,
      );
    }

    // Right legend
    const legX = Math.round(w * 0.66);
    const maxItems = Math.min(dataset.categories.length, 9);
    for (let i = 0; i < maxItems; i++) {
      const ly = padT + 14 + i * 20;
      const color = palette[i % palette.length];
      const pct = Math.round((Math.max(0, s0.values[i] ?? 0) / total) * 100);
      const label = `${dataset.categories[i] ?? `#${i + 1}`} (${pct}%)`;
      parts.push(
        `<rect x="${legX}" y="${ly - 8}" width="9" height="9" rx="2" fill="${color}"/>`,
        `<text x="${legX + 14}" y="${ly}" font-size="10.5" fill="#334155">${escapeHtml(label.slice(0, 18))}</text>`,
      );
    }
  } else if (chart.chartType === 'bar') {
    const allVals = dataset.series.flatMap((s) => s.values);
    const maxVal = Math.max(1, ...allVals.map((v) => Math.max(0, v)));
    const catCount = dataset.categories.length;
    const rowStep = plotH / Math.max(1, catCount);
    const seriesCount = dataset.series.length;
    const barH = Math.max(4, Math.min(18, (rowStep * 0.72) / seriesCount));

    for (let t = 0; t <= 4; t++) {
      const gx = padL + (plotW * t) / 4;
      const tickVal = (maxVal * t) / 4;
      parts.push(
        `<line x1="${gx.toFixed(1)}" y1="${padT}" x2="${gx.toFixed(1)}" y2="${padT + plotH}" stroke="#e2e8f0" stroke-width="1"/>`,
        `<text x="${gx.toFixed(1)}" y="${padT + plotH + 14}" text-anchor="middle" font-size="9.5" fill="#64748b">${escapeHtml(formatCompactChartVal(tickVal, dataset.series[0]?.isPercent))}</text>`,
      );
    }

    dataset.categories.forEach((cat, cIdx) => {
      const baseY = padT + cIdx * rowStep + (rowStep - barH * seriesCount) / 2;
      parts.push(
        `<text x="${padL - 6}" y="${(padT + cIdx * rowStep + rowStep / 2 + 3).toFixed(1)}" text-anchor="end" font-size="9.5" fill="#334155">${escapeHtml(cat.slice(0, 8))}</text>`,
      );
      dataset.series.forEach((s, sIdx) => {
        const v = Math.max(0, s.values[cIdx] ?? 0);
        const bw = (v / maxVal) * plotW;
        const by = baseY + sIdx * barH;
        const color = s.color || palette[sIdx % palette.length];
        parts.push(
          `<rect x="${padL}" y="${by.toFixed(1)}" width="${Math.max(1, bw).toFixed(1)}" height="${Math.max(2, barH - 1.5).toFixed(1)}" rx="2" fill="${color}"/>`,
        );
      });
    });
  } else {
    // Column / Stacked Column / Line / Area / Combo / Scatter
    const catCount = dataset.categories.length;
    const isStacked = chart.chartType === 'stacked_column';
    let maxVal = 1;
    let minVal = 0;
    if (isStacked) {
      for (let i = 0; i < catCount; i++) {
        let sum = 0;
        for (const s of dataset.series) sum += Math.max(0, s.values[i] ?? 0);
        if (sum > maxVal) maxVal = sum;
      }
    } else {
      for (const s of dataset.series) {
        for (const v of s.values) {
          if (v > maxVal) maxVal = v;
          if (v < minVal) minVal = v;
        }
      }
    }
    const span = Math.max(1e-6, maxVal - minVal);
    const valToY = (v: number) => padT + plotH - ((v - minVal) / span) * plotH;
    const zeroY = valToY(0);

    for (let t = 0; t <= 4; t++) {
      const gy = padT + (plotH * t) / 4;
      const tickVal = maxVal - (span * t) / 4;
      parts.push(
        `<line x1="${padL}" y1="${gy.toFixed(1)}" x2="${padL + plotW}" y2="${gy.toFixed(1)}" stroke="#e2e8f0" stroke-width="1"/>`,
        `<text x="${padL - 6}" y="${(gy + 3).toFixed(1)}" text-anchor="end" font-size="9.5" fill="#64748b">${escapeHtml(formatCompactChartVal(tickVal, dataset.series[0]?.isPercent))}</text>`,
      );
    }
    parts.push(
      `<line x1="${padL}" y1="${zeroY.toFixed(1)}" x2="${padL + plotW}" y2="${zeroY.toFixed(1)}" stroke="#cbd5e1" stroke-width="1.2"/>`,
    );

    const colStep = plotW / Math.max(1, catCount);
    const labelStride = catCount > 10 ? Math.ceil(catCount / 8) : 1;
    dataset.categories.forEach((cat, idx) => {
      if (idx % labelStride !== 0 && idx !== catCount - 1) return;
      const cx = padL + idx * colStep + colStep / 2;
      parts.push(
        `<text x="${cx.toFixed(1)}" y="${padT + plotH + 15}" text-anchor="middle" font-size="9.5" fill="#475569">${escapeHtml(cat.slice(0, 8))}</text>`,
      );
    });

    if (chart.chartType === 'line' || chart.chartType === 'area' || chart.chartType === 'scatter') {
      dataset.series.forEach((s, sIdx) => {
        const color = s.color || palette[sIdx % palette.length];
        const pts: Array<{ x: number; y: number }> = [];
        for (let i = 0; i < catCount; i++) {
          const x = padL + i * colStep + colStep / 2;
          const y = valToY(s.values[i] ?? 0);
          pts.push({ x, y });
        }
        if (chart.chartType === 'area' && pts.length >= 2) {
          const areaD =
            `M ${pts[0].x.toFixed(1)} ${zeroY.toFixed(1)} ` +
            pts.map((p) => `L ${p.x.toFixed(1)} ${p.y.toFixed(1)}`).join(' ') +
            ` L ${pts[pts.length - 1].x.toFixed(1)} ${zeroY.toFixed(1)} Z`;
          parts.push(`<path d="${areaD}" fill="${color}" fill-opacity="0.16"/>`);
        }
        if (chart.chartType !== 'scatter' && pts.length >= 2) {
          const lineD = pts.map((p, idx) => `${idx === 0 ? 'M' : 'L'} ${p.x.toFixed(1)} ${p.y.toFixed(1)}`).join(' ');
          parts.push(`<path d="${lineD}" fill="none" stroke="${color}" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"/>`);
        }
        pts.forEach((p) => {
          parts.push(`<circle cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="${chart.chartType === 'scatter' ? 4 : 3}" fill="${color}" stroke="#ffffff" stroke-width="1"/>`);
        });
      });
    } else if (isStacked) {
      const barW = Math.max(6, Math.min(36, colStep * 0.58));
      for (let i = 0; i < catCount; i++) {
        let acc = 0;
        const bx = padL + i * colStep + (colStep - barW) / 2;
        dataset.series.forEach((s, sIdx) => {
          const v = Math.max(0, s.values[i] ?? 0);
          const yBot = valToY(acc);
          acc += v;
          const yTop = valToY(acc);
          const color = s.color || palette[sIdx % palette.length];
          parts.push(
            `<rect x="${bx.toFixed(1)}" y="${yTop.toFixed(1)}" width="${barW.toFixed(1)}" height="${Math.max(1, yBot - yTop).toFixed(1)}" fill="${color}"/>`,
          );
        });
      }
    } else {
      const barSeries = dataset.series.filter((s) => !(chart.chartType === 'combo' && s.seriesType === 'line'));
      const lineSeries = chart.chartType === 'combo' ? dataset.series.filter((s) => s.seriesType === 'line') : [];
      const groupW = Math.min(colStep * 0.72, 48);
      const barW = Math.max(4, groupW / Math.max(1, barSeries.length) - 2);

      barSeries.forEach((s, bIdx) => {
        const color = s.color || palette[bIdx % palette.length];
        for (let i = 0; i < catCount; i++) {
          const v = s.values[i] ?? 0;
          const bx = padL + i * colStep + (colStep - groupW) / 2 + bIdx * (barW + 2);
          const vy = valToY(v);
          const topY = Math.min(vy, zeroY);
          const bh = Math.max(1, Math.abs(zeroY - vy));
          parts.push(
            `<rect x="${bx.toFixed(1)}" y="${topY.toFixed(1)}" width="${barW.toFixed(1)}" height="${bh.toFixed(1)}" rx="2" fill="${color}"/>`,
          );
        }
      });

      lineSeries.forEach((s, lIdx) => {
        const color = s.color || palette[(barSeries.length + lIdx) % palette.length];
        const pts = dataset.categories.map((_, i) => ({
          x: padL + i * colStep + colStep / 2,
          y: valToY(s.values[i] ?? 0),
        }));
        if (pts.length >= 2) {
          const d = pts.map((p, idx) => `${idx === 0 ? 'M' : 'L'} ${p.x.toFixed(1)} ${p.y.toFixed(1)}`).join(' ');
          parts.push(`<path d="${d}" fill="none" stroke="${color}" stroke-width="2.2"/>`);
        }
        pts.forEach((p) => {
          parts.push(`<circle cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="3" fill="${color}" stroke="#ffffff" stroke-width="1"/>`);
        });
      });
    }

    // Bottom legend
    if (legendH > 0) {
      let lx = padL;
      const ly = h - 10;
      dataset.series.forEach((s, idx) => {
        const color = s.color || palette[idx % palette.length];
        const name = (s.name || `系列 ${idx + 1}`).slice(0, 12);
        if (lx > w - 70) return;
        parts.push(
          `<rect x="${lx}" y="${ly - 8}" width="9" height="9" rx="2" fill="${color}"/>`,
          `<text x="${lx + 13}" y="${ly}" font-size="10" fill="#334155">${escapeHtml(name)}</text>`,
        );
        lx += 24 + name.length * 10;
      });
    }
  }

  parts.push('</svg>');
  return `<div class="print-chart-box">${parts.join('')}</div>`;
}

function buildSingleSheetSection(
  snapshot: WorkbookSnapshotView,
  sh: SheetSnapshotView,
  settings: PrintSettings,
  printableWpx: number,
  printableHpx: number,
  isFirst: boolean,
): string {
  const stylesDict = snapshot.styles ?? {};
  const { maxR, maxC } = computeSheetUsedBounds(sh);

  const mergeSpan = new Map<string, { rs: number; cs: number }>();
  const covered = new Set<string>();
  for (const m of sh.mergeData ?? []) {
    if (m.startRow > maxR || m.startColumn > maxC) continue;
    const endRow = Math.min(maxR, m.endRow);
    const endCol = Math.min(maxC, m.endColumn);
    const rs = endRow - m.startRow + 1;
    const cs = endCol - m.startColumn + 1;
    mergeSpan.set(`${m.startRow}:${m.startColumn}`, { rs, cs });
    for (let r = m.startRow; r <= endRow; r++) {
      for (let c = m.startColumn; c <= endCol; c++) {
        if (r === m.startRow && c === m.startColumn) continue;
        covered.add(`${r}:${c}`);
      }
    }
  }

  const visibleCols: number[] = [];
  let totalNaturalW = settings.excelShowRowColHeaders ? 38 : 0;
  for (let c = 0; c <= maxC; c++) {
    if (sh.columnData?.[c]?.hd === 1) continue;
    visibleCols.push(c);
    const colW = sh.columnData?.[c]?.w ?? sh.defaultColumnWidth ?? 88;
    totalNaturalW += Math.max(32, Math.min(360, Number(colW) || 88));
  }

  let totalNaturalH = settings.excelShowRowColHeaders ? 24 : 0;
  const visibleRows: number[] = [];
  for (let r = 0; r <= maxR; r++) {
    if (sh.rowData?.[r]?.hd === 1) continue;
    visibleRows.push(r);
    const rowH = sh.rowData?.[r]?.h ?? sh.defaultRowHeight ?? 24;
    totalNaturalH += Math.max(18, Math.min(240, Number(rowH) || 24));
  }

  const freezeRows = settings.excelRepeatHeaders
    ? Math.min(maxR + 1, Math.max(0, sh.freeze?.ySplit ?? 0))
    : 0;

  const colGroupHtml = `<colgroup>${
    settings.excelShowRowColHeaders ? '<col style="width:38px;" />' : ''
  }${visibleCols
    .map((c) => {
      const colW = Math.max(32, Math.min(360, Number(sh.columnData?.[c]?.w ?? sh.defaultColumnWidth ?? 88) || 88));
      return `<col style="width:${Math.round(colW)}px;" />`;
    })
    .join('')}</colgroup>`;

  const colLetterHeaderRow = settings.excelShowRowColHeaders
    ? `<tr class="sheet-rc-header-row"><th class="sheet-rc-corner"></th>${visibleCols
        .map((c) => `<th class="sheet-rc-col-head">${escapeHtml(colIndexToLetters(c))}</th>`)
        .join('')}</tr>`
    : '';

  const renderRow = (r: number, isFrozenHeader: boolean): string => {
    const rowH = sh.rowData?.[r]?.h;
    let cellsHtml = settings.excelShowRowColHeaders
      ? `<th class="sheet-rc-row-head">${r + 1}</th>`
      : '';

    for (const c of visibleCols) {
      const key = `${r}:${c}`;
      if (covered.has(key)) continue;
      const span = mergeSpan.get(key);
      const cell = sh.cellData[r]?.[c];
      const st = typeof cell?.s === 'string' ? stylesDict[cell.s] : undefined;
      const text = formatExcelCellText(cell, st);

      const css: string[] = [];
      const bgObj = st?.bg as { rgb?: string } | undefined;
      const clObj = st?.cl as { rgb?: string } | undefined;
      const ulObj = st?.ul as { s?: number } | undefined;
      const stObj = st?.st as { s?: number } | undefined;
      const bdObj = st?.bd as Record<string, { cl?: { rgb?: string }; s?: number }> | undefined;

      if (settings.printBackground && bgObj?.rgb) {
        css.push(`background:${escapeHtml(String(bgObj.rgb))}`);
      }
      if (clObj?.rgb) {
        css.push(`color:${escapeHtml(String(clObj.rgb))}`);
      }
      if (st?.bl) css.push('font-weight:700');
      if (st?.it) css.push('font-style:italic');
      if (ulObj?.s || stObj?.s) {
        const decs: string[] = [];
        if (ulObj?.s) decs.push('underline');
        if (stObj?.s) decs.push('line-through');
        css.push(`text-decoration:${decs.join(' ')}`);
      }
      if (typeof st?.fs === 'number' && Number.isFinite(st.fs)) {
        css.push(`font-size:${Math.max(7.5, Math.min(28, st.fs))}pt`);
      }
      if (typeof st?.ff === 'string' && st.ff.trim()) {
        css.push(`font-family:${escapeHtml(st.ff)}, ${PRINT_FONT_STACK}`);
      }
      if (st?.ht === 2) css.push('text-align:center');
      else if (st?.ht === 3 || (st?.ht === undefined && typeof cell?.v === 'number')) {
        css.push('text-align:right');
      } else {
        css.push('text-align:left');
      }
      if (st?.vt === 1) css.push('vertical-align:top');
      else if (st?.vt === 3) css.push('vertical-align:bottom');
      else css.push('vertical-align:middle');

      if (st?.tb === 3) {
        css.push('white-space:pre-wrap;word-break:break-word');
      }

      if (bdObj) {
        const sideMap: Array<[string, string]> = [
          ['t', 'border-top'],
          ['r', 'border-right'],
          ['b', 'border-bottom'],
          ['l', 'border-left'],
        ];
        for (const [k, prop] of sideMap) {
          const side = bdObj[k];
          if (side && side.s) {
            const bColor = side.cl?.rgb ? escapeHtml(String(side.cl.rgb)) : '#334155';
            const bWidth = side.s >= 8 ? '2px' : '1px';
            css.push(`${prop}:${bWidth} solid ${bColor}`);
          }
        }
      }

      const tag = isFrozenHeader ? 'th' : 'td';
      const attrs = [
        span && span.rs > 1 ? `rowspan="${span.rs}"` : '',
        span && span.cs > 1 ? `colspan="${span.cs}"` : '',
        css.length > 0 ? `style="${css.join(';')}"` : '',
      ]
        .filter(Boolean)
        .join(' ');

      cellsHtml += `<${tag}${attrs ? ` ${attrs}` : ''}>${escapeHtml(text).replace(/\n/g, '<br/>')}</${tag}>`;
    }

    const rowStyle = rowH ? ` style="height:${Math.max(18, Math.round(rowH))}px"` : '';
    return `<tr${rowStyle}>${cellsHtml}</tr>`;
  };

  const theadRows: string[] = [];
  const tbodyRows: string[] = [];
  if (colLetterHeaderRow) theadRows.push(colLetterHeaderRow);

  for (const r of visibleRows) {
    if (r < freezeRows) {
      theadRows.push(renderRow(r, true));
    } else {
      tbodyRows.push(renderRow(r, false));
    }
  }

  const sheetCharts = (snapshot.charts ?? []).filter((ch) => ch.sheetId === sh.id);
  const chartsHtml =
    sheetCharts.length > 0
      ? `<div class="print-charts-grid">${sheetCharts.map((ch) => buildSheetChartSvgHtml(snapshot, ch)).join('')}</div>`
      : '';

  // Compute CSS fit scaling ratio
  let fitScale = 1;
  if (settings.excelFitMode === 'fit-width' && totalNaturalW > printableWpx) {
    fitScale = Math.max(0.32, printableWpx / totalNaturalW);
  } else if (settings.excelFitMode === 'fit-page') {
    const wRatio = totalNaturalW > printableWpx ? printableWpx / totalNaturalW : 1;
    const extraChartsH = sheetCharts.length > 0 ? 320 : 0;
    const hRatio =
      totalNaturalH + extraChartsH + 34 > printableHpx
        ? printableHpx / (totalNaturalH + extraChartsH + 34)
        : 1;
    fitScale = Math.max(0.28, Math.min(wRatio, hRatio));
  }

  const scaleStyle = fitScale < 0.995 ? ` style="zoom:${fitScale.toFixed(4)};"` : '';

  return `<section class="sheet-print-section${isFirst ? '' : ' sheet-page-break-before'}">
    <div class="sheet-title-strip">
      <strong>${escapeHtml(sh.name)}</strong>
      <span>${visibleRows.length} 行 × ${visibleCols.length} 列</span>
    </div>
    <div class="sheet-table-fit-wrap"${scaleStyle}>
      <table class="excel-print-table${settings.excelShowGridlines ? ' has-gridlines' : ''}" style="width:${Math.round(totalNaturalW)}px;">
        ${colGroupHtml}
        ${theadRows.length > 0 ? `<thead>${theadRows.join('')}</thead>` : ''}
        <tbody>${tbodyRows.join('')}</tbody>
      </table>
      ${chartsHtml}
    </div>
  </section>`;
}

function buildExcelCss(settings: PrintSettings): string {
  return `
  .sheet-print-section {
    color: #0f172a;
    background: #ffffff;
    font-family: ${PRINT_FONT_STACK};
  }
  .sheet-page-break-before {
    page-break-before: always;
    break-before: page;
  }
  .sheet-title-strip {
    display: flex;
    align-items: baseline;
    justify-content: space-between;
    margin-bottom: 8px;
    padding-bottom: 5px;
    border-bottom: 1.5px solid #cbd5e1;
    font-size: 10.5pt;
  }
  .sheet-title-strip strong {
    font-size: 11.5pt;
    color: #0f172a;
  }
  .sheet-title-strip span {
    font-size: 8.5pt;
    color: #64748b;
  }
  .sheet-table-fit-wrap {
    width: 100%;
    overflow: visible;
  }
  .excel-print-table {
    border-collapse: collapse;
    table-layout: fixed;
    font-size: 9pt;
    font-variant-numeric: tabular-nums;
    background: #ffffff;
  }
  .excel-print-table thead {
    display: table-header-group;
  }
  .excel-print-table tr {
    page-break-inside: avoid;
    break-inside: avoid;
  }
  .excel-print-table th,
  .excel-print-table td {
    padding: 3px 6px;
    border: ${settings.excelShowGridlines ? '1px solid #cbd5e1' : '1px solid transparent'};
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
    color: #0f172a;
  }
  .sheet-rc-corner,
  .sheet-rc-col-head,
  .sheet-rc-row-head {
    background: #f1f5f9 !important;
    color: #475569 !important;
    font-weight: 600 !important;
    text-align: center !important;
    font-size: 8.5pt !important;
    border: 1px solid #cbd5e1 !important;
  }
  .print-charts-grid {
    margin-top: 14px;
    display: flex;
    flex-wrap: wrap;
    gap: 12px;
  }
  .print-chart-box {
    break-inside: avoid;
    page-break-inside: avoid;
    background: #ffffff;
  }`;
}

function buildExcelHtml(
  source: Extract<PrintDocumentSource, { docType: 'sheet' }>,
  settings: PrintSettings,
  target: 'server-pdf' | 'client-zero-url' | 'preview',
): string {
  const paper = getPaperDimensionsMm(settings.paperSize, settings.orientation);
  const margin =
    target === 'server-pdf'
      ? getServerMarginMm(settings.margins, settings.showHeaderFooter)
      : getMarginMm(settings.margins);
  const scale = clampScale(settings.scale);
  const printableWpx = Math.max(240, mmToPx(paper.width - margin.left - margin.right) / scale);
  const printableHpx = Math.max(240, mmToPx(paper.height - margin.top - margin.bottom) / scale);

  const orderedIds =
    source.snapshot.sheetOrder.length > 0
      ? source.snapshot.sheetOrder
      : Object.keys(source.snapshot.sheets);
  const sheetsToPrint: SheetSnapshotView[] =
    settings.excelScope === 'all'
      ? orderedIds
          .map((id) => source.snapshot.sheets[id])
          .filter((sh): sh is SheetSnapshotView => Boolean(sh) && sh.hidden !== 1)
      : [
          source.snapshot.sheets[source.activeSheetId] ??
            source.snapshot.sheets[orderedIds[0] ?? ''],
        ].filter((sh): sh is SheetSnapshotView => Boolean(sh));

  const sectionsHtml = sheetsToPrint
    .map((sh, idx) =>
      buildSingleSheetSection(source.snapshot, sh, settings, printableWpx, printableHpx, idx === 0),
    )
    .join('');

  const bgAdjust = settings.printBackground ? 'exact' : 'economy';
  const watermarkHtml = buildWatermarkMarkup(settings.watermarkText);

  if (target === 'preview') {
    const padTop = Math.round(mmToPx(margin.top));
    const padRight = Math.round(mmToPx(margin.right));
    const padBottom = Math.round(mmToPx(margin.bottom));
    const padLeft = Math.round(mmToPx(margin.left));

    const paperCards = sheetsToPrint
      .map((sh, idx) => {
        const sec = buildSingleSheetSection(
          source.snapshot,
          sh,
          settings,
          printableWpx,
          printableHpx,
          true,
        );
        const pageNum = formatPreviewPageNumber(settings.pageNumberFormat, idx + 1, sheetsToPrint.length);
        const headerBar = settings.showHeaderFooter
          ? `<div class="preview-hf-header"><span>${escapeHtml(settings.headerText)}</span><span>${escapeHtml(new Date().toLocaleDateString('zh-CN'))}</span></div>`
          : '';
        const footerBar = settings.showHeaderFooter
          ? `<div class="preview-hf-footer"><span>${escapeHtml(settings.footerText)}</span><span>${escapeHtml(pageNum)}</span></div>`
          : '';
        return `<div class="preview-paper-sheet">
          ${watermarkHtml}
          <div class="preview-sheet-inner" style="padding:${padTop}px ${padRight}px ${padBottom}px ${padLeft}px;">
            ${headerBar}
            <div style="zoom:${scale};overflow-x:auto;flex:1;">${sec}</div>
            ${footerBar}
          </div>
        </div>`;
      })
      .join('');

    return `<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8" />
<title>${escapeHtml(source.docTitle || '表格预览')}</title>
<style>
  * { box-sizing: border-box; }
  ${buildPreviewDeskCss(paper.width, paper.height)}
  ${buildExcelCss(settings)}
  ${buildWatermarkCss(true)}
  .preview-sheet-inner {
    flex: 1;
    display: flex;
    flex-direction: column;
    position: relative;
    z-index: 1;
  }
</style>
</head>
<body>
  <div class="preview-desk">${paperCards}</div>
</body>
</html>`;
  }

  if (target === 'client-zero-url') {
    const pageCssSize = `${paper.width}mm ${paper.height}mm`;
    const bodyWrap = settings.showHeaderFooter
      ? `<table class="zero-url-frame">
          <thead><tr><td><div class="zero-url-header-bar"><span>${escapeHtml(settings.headerText)}</span><span>${escapeHtml(new Date().toLocaleDateString('zh-CN'))}</span></div></td></tr></thead>
          <tbody><tr><td>${sectionsHtml}</td></tr></tbody>
          ${
            settings.footerText
              ? `<tfoot><tr><td><div class="zero-url-footer-bar"><span>${escapeHtml(settings.footerText)}</span><span></span></div></td></tr></tfoot>`
              : ''
          }
        </table>`
      : sectionsHtml;

    return `<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8" />
<title>${escapeHtml(source.docTitle || '电子表格')}</title>
<style>
  @page { size: ${pageCssSize}; margin: 0 !important; }
  * { box-sizing: border-box; }
  html, body {
    margin: 0;
    padding: 0;
    background: #ffffff;
    color: #0f172a;
    -webkit-print-color-adjust: ${bgAdjust};
    print-color-adjust: ${bgAdjust};
  }
  .zero-url-page-shell {
    padding: ${margin.top}mm ${margin.right}mm ${margin.bottom}mm ${margin.left}mm;
    zoom: ${scale};
  }
  ${buildRunningHeaderFooterCss()}
  ${buildExcelCss(settings)}
  ${buildWatermarkCss(false)}
</style>
</head>
<body>
  ${watermarkHtml}
  <div class="zero-url-page-shell">${bodyWrap}</div>
</body>
</html>`;
  }

  return `<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8" />
<title>${escapeHtml(source.docTitle || '电子表格')}</title>
<style>
  * { box-sizing: border-box; }
  html, body {
    margin: 0;
    padding: 0;
    background: #ffffff;
    color: #0f172a;
    -webkit-print-color-adjust: ${bgAdjust};
    print-color-adjust: ${bgAdjust};
  }
  ${buildExcelCss(settings)}
  ${buildWatermarkCss(false)}
</style>
</head>
<body>
  ${watermarkHtml}
  ${sectionsHtml}
</body>
</html>`;
}

// ============================================================================
// 3. PPT Slide Deck Builder (1-Slide / 2-Handout / 4-Handout / Notes)
// ============================================================================

function getPolygonPointsPx(kind: SlideShapeKind, w: number, h: number, strokePad: number): string {
  const p = strokePad;
  const x0 = p;
  const y0 = p;
  const x1 = Math.max(p + 1, w - p);
  const y1 = Math.max(p + 1, h - p);
  const rw = x1 - x0;
  const rh = y1 - y0;
  const cx = x0 + rw / 2;
  const cy = y0 + rh / 2;

  switch (kind) {
    case 'triangle':
      return `${cx},${y0} ${x1},${y1} ${x0},${y1}`;
    case 'diamond':
      return `${cx},${y0} ${x1},${cy} ${cx},${y1} ${x0},${cy}`;
    case 'hexagon': {
      const dx = Math.min(rw * 0.35, Math.min(rw, rh) * 0.25);
      return `${x0 + dx},${y0} ${x1 - dx},${y0} ${x1},${cy} ${x1 - dx},${y1} ${x0 + dx},${y1} ${x0},${cy}`;
    }
    case 'octagon': {
      const d = Math.min(rw, rh) * 0.2929;
      return `${x0 + d},${y0} ${x1 - d},${y0} ${x1},${y0 + d} ${x1},${y1 - d} ${x1 - d},${y1} ${x0 + d},${y1} ${x0},${y1 - d} ${x0},${y0 + d}`;
    }
    case 'plus': {
      const t = Math.min(rw, rh) * 0.25;
      return `${x0 + t},${y0} ${x1 - t},${y0} ${x1 - t},${y0 + t} ${x1},${y0 + t} ${x1},${y1 - t} ${x1 - t},${y1 - t} ${x1 - t},${y1} ${x0 + t},${y1} ${x0 + t},${y1 - t} ${x0},${y1 - t} ${x0},${y0 + t} ${x0 + t},${y0 + t}`;
    }
    case 'star5': {
      const pts: string[] = [];
      const rx = rw / 2;
      const ry = rh / 2;
      for (let i = 0; i < 10; i++) {
        const angle = -Math.PI / 2 + (i * Math.PI) / 5;
        const factor = i % 2 === 0 ? 1 : 0.4;
        pts.push(`${(cx + Math.cos(angle) * rx * factor).toFixed(1)},${(cy + Math.sin(angle) * ry * factor).toFixed(1)}`);
      }
      return pts.join(' ');
    }
    case 'rightArrow': {
      const headW = Math.min(rw * 0.45, rh * 0.65);
      const shaftTop = y0 + rh * 0.25;
      const shaftBot = y1 - rh * 0.25;
      return `${x0},${shaftTop} ${x1 - headW},${shaftTop} ${x1 - headW},${y0} ${x1},${cy} ${x1 - headW},${y1} ${x1 - headW},${shaftBot} ${x0},${shaftBot}`;
    }
    case 'leftArrow': {
      const headW = Math.min(rw * 0.45, rh * 0.65);
      const shaftTop = y0 + rh * 0.25;
      const shaftBot = y1 - rh * 0.25;
      return `${x1},${shaftTop} ${x0 + headW},${shaftTop} ${x0 + headW},${y0} ${x0},${cy} ${x0 + headW},${y1} ${x0 + headW},${shaftBot} ${x1},${shaftBot}`;
    }
    case 'upArrow': {
      const headH = Math.min(rh * 0.45, rw * 0.65);
      const shaftL = x0 + rw * 0.25;
      const shaftR = x1 - rw * 0.25;
      return `${shaftL},${y1} ${shaftL},${y0 + headH} ${x0},${y0 + headH} ${cx},${y0} ${x1},${y0 + headH} ${shaftR},${y0 + headH} ${shaftR},${y1}`;
    }
    case 'downArrow': {
      const headH = Math.min(rh * 0.45, rw * 0.65);
      const shaftL = x0 + rw * 0.25;
      const shaftR = x1 - rw * 0.25;
      return `${shaftL},${y0} ${shaftL},${y1 - headH} ${x0},${y1 - headH} ${cx},${y1} ${x1},${y1 - headH} ${shaftR},${y1 - headH} ${shaftR},${y0}`;
    }
    case 'chevron': {
      const notch = Math.min(rw * 0.42, Math.min(rw, rh) * 0.5);
      return `${x0},${y0} ${x1 - notch},${y0} ${x1},${cy} ${x1 - notch},${y1} ${x0},${y1} ${x0 + notch},${cy}`;
    }
    case 'pentagon': {
      const notch = Math.min(rw * 0.35, rh * 0.5);
      return `${x0},${y0} ${x1 - notch},${y0} ${x1},${cy} ${x1 - notch},${y1} ${x0},${y1}`;
    }
    case 'parallelogram': {
      const skew = Math.min(rw * 0.25, rh * 0.35);
      return `${x0 + skew},${y0} ${x1},${y0} ${x1 - skew},${y1} ${x0},${y1}`;
    }
    default:
      return `${x0},${y0} ${x1},${y0} ${x1},${y1} ${x0},${y1}`;
  }
}

function parseSvgGradientDef(id: string, gradientCss: string | undefined): string {
  if (!gradientCss) return '';
  const stopRegex = /(#[0-9a-fA-F]{3,8}|rgba?\([^)]+\))(?:\s+([\d.]+)%)?/g;

  if (/radial-gradient\(/i.test(gradientCss)) {
    const innerMatch = /radial-gradient\(([\s\S]+)\)/i.exec(gradientCss);
    if (!innerMatch) return '';
    const raw = innerMatch[1];
    const atMatch = /at\s+(\d+(?:\.\d+)?)%\s+(\d+(?:\.\d+)?)%/i.exec(raw);
    const cx = atMatch ? `${atMatch[1]}%` : '50%';
    const cy = atMatch ? `${atMatch[2]}%` : '50%';
    const matches = [...raw.matchAll(stopRegex)];
    if (matches.length < 2) return '';
    const stops = matches
      .map((m, idx) => {
        const off = m[2] ? `${m[2]}%` : `${Math.round((idx / (matches.length - 1)) * 100)}%`;
        return `<stop offset="${off}" stop-color="${escapeHtml(m[1])}"/>`;
      })
      .join('');
    return `<radialGradient id="${id}" cx="${cx}" cy="${cy}" r="72%">${stops}</radialGradient>`;
  }

  if (/linear-gradient\(/i.test(gradientCss)) {
    const innerMatch = /linear-gradient\(([\s\S]+)\)/i.exec(gradientCss);
    if (!innerMatch) return '';
    const raw = innerMatch[1];
    const angleMatch = /(-?\d+(?:\.\d+)?)deg/i.exec(raw);
    const angleDeg = angleMatch ? Number(angleMatch[1]) : 180;
    const rad = ((angleDeg - 90) * Math.PI) / 180;
    const dx = Math.cos(rad);
    const dy = Math.sin(rad);
    const x1 = `${Math.round((0.5 - dx * 0.5) * 100)}%`;
    const y1 = `${Math.round((0.5 - dy * 0.5) * 100)}%`;
    const x2 = `${Math.round((0.5 + dx * 0.5) * 100)}%`;
    const y2 = `${Math.round((0.5 + dy * 0.5) * 100)}%`;
    const matches = [...raw.matchAll(stopRegex)];
    if (matches.length < 2) return '';
    const stops = matches
      .map((m, idx) => {
        const off = m[2] ? `${m[2]}%` : `${Math.round((idx / (matches.length - 1)) * 100)}%`;
        return `<stop offset="${off}" stop-color="${escapeHtml(m[1])}"/>`;
      })
      .join('');
    return `<linearGradient id="${id}" x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}">${stops}</linearGradient>`;
  }

  return '';
}

function borderDashToSvg(dash: SlideElementData['borderDash'], strokeWidth: number): string {
  if (dash === 'dashed') return `${strokeWidth * 4} ${strokeWidth * 2.5}`;
  if (dash === 'dotted') return `${strokeWidth * 1.4} ${strokeWidth * 2}`;
  return '';
}

function formatSlideTableBorder(
  side: SlideTableBorderSide | undefined,
  fallbackColor: string | undefined,
): string {
  if (side?.none) return 'none';
  if (side?.color) return `${side.width ?? 0.75}px ${side.dash ?? 'solid'} ${side.color}`;
  if (fallbackColor) return `0.75px solid ${fallbackColor}`;
  return 'none';
}

function renderSlideParagraphsHtml(
  paragraphs: SlideParagraph[],
  fallbackColor: string,
  fallbackFontSize: number,
  fontScale = 1,
): string {
  const fit = Number.isFinite(fontScale) && fontScale > 0.3 ? fontScale : 1;
  return paragraphs
    .map((p) => {
      const hasContent = p.runs.some((r) => r.text.length > 0);
      const padLeft =
        p.marginLeft !== undefined
          ? `${p.marginLeft}px`
          : p.level
            ? `${p.level * 16}px`
            : undefined;
      const maxFs =
        (hasContent
          ? p.runs.reduce((m, r) => (r.fontSize && r.fontSize > m ? r.fontSize : m), 0) ||
            fallbackFontSize
          : (p.emptyFontSize ?? fallbackFontSize)) * fit;

      const pCss: string[] = [
        `font-size:${Math.round(maxFs * 100) / 100}px`,
        `text-align:${p.align ?? 'left'}`,
        `line-height:${
          p.lineHeightPx ? `${Math.round(p.lineHeightPx * fit * 10) / 10}px` : (p.lineHeight ?? 1.18)
        }`,
      ];
      if (p.spaceBefore) pCss.push(`margin-top:${Math.round(p.spaceBefore * fit * 10) / 10}px`);
      if (p.spaceAfter) pCss.push(`margin-bottom:${Math.round(p.spaceAfter * fit * 10) / 10}px`);
      if (padLeft) pCss.push(`padding-left:${padLeft}`);
      if (p.indent) pCss.push(`text-indent:${p.indent}px`);

      const bulletHtml =
        p.bullet && hasContent
          ? `<span style="color:${escapeHtml(p.bulletColor ?? p.runs[0]?.color ?? fallbackColor)};font-size:${Math.round((p.bulletFontSize ?? p.runs[0]?.fontSize ?? fallbackFontSize) * fit * 100) / 100}px;${p.bulletFontFamily ? `font-family:${escapeHtml(composeMetricSlideFontFamily(p.bulletFontFamily) ?? PRINT_FONT_STACK)};` : ''}">${escapeHtml(p.bullet)} </span>`
          : '';

      const runsHtml = hasContent
        ? p.runs
            .map((r) => {
              const rCss: string[] = [
                `color:${escapeHtml(r.color ?? fallbackColor)}`,
                `font-size:${Math.round((r.fontSize ?? fallbackFontSize) * fit * 100) / 100}px`,
                `font-weight:${r.bold ? 700 : 400}`,
                `font-style:${r.italic ? 'italic' : 'normal'}`,
              ];
              const decs: string[] = [];
              if (r.underline) decs.push('underline');
              if (r.strike) decs.push('line-through');
              if (decs.length > 0) rCss.push(`text-decoration:${decs.join(' ')}`);
              if (r.fontFamily) {
                const ff = composeMetricSlideFontFamily(r.fontFamily);
                if (ff) rCss.push(`font-family:${escapeHtml(ff)}`);
              }
              if (r.letterSpacing) rCss.push(`letter-spacing:${r.letterSpacing}px`);
              if (r.textTransform) rCss.push(`text-transform:${r.textTransform}`);
              if (r.smallCaps) rCss.push('font-variant:small-caps');
              if (r.verticalAlign) rCss.push(`vertical-align:${r.verticalAlign}`);
              return `<span style="${rCss.join(';')}">${escapeHtml(r.text).replace(/\n/g, '<br/>')}</span>`;
            })
            .join('')
        : '<span>&nbsp;</span>';

      return `<div class="slide-p-para" style="${pCss.join(';')}">${bulletHtml}${runsHtml}</div>`;
    })
    .join('');
}

function renderSlideChartSvgHtml(chart: SlideChartData, w: number, h: number): string {
  const safeW = Math.max(80, Math.round(w));
  const safeH = Math.max(60, Math.round(h));
  const titleH = chart.title ? 24 : 8;
  const legendH = chart.showLegend ? 18 : 0;
  const padL = 40;
  const padR = 14;
  const padT = titleH + 6;
  const padB = 26 + legendH;
  const plotW = Math.max(30, safeW - padL - padR);
  const plotH = Math.max(30, safeH - padT - padB);
  const parts: string[] = [];

  parts.push(
    `<svg xmlns="http://www.w3.org/2000/svg" width="${safeW}" height="${safeH}" viewBox="0 0 ${safeW} ${safeH}" style="display:block;font-family:${escapeHtml(PRINT_FONT_STACK)};">`,
  );
  if (chart.bgColor && chart.bgColor !== 'transparent') {
    parts.push(`<rect x="0" y="0" width="${safeW}" height="${safeH}" fill="${escapeHtml(chart.bgColor)}"/>`);
  }
  if (chart.title) {
    parts.push(
      `<text x="${safeW / 2}" y="17" text-anchor="middle" font-size="${chart.titleFontSize ?? 12}" font-weight="600" fill="${escapeHtml(chart.titleColor ?? '#0f172a')}">${escapeHtml(chart.title)}</text>`,
    );
  }

  if (chart.chartType === 'pie' || chart.chartType === 'doughnut') {
    const s0 = chart.series[0];
    if (s0) {
      const total = s0.values.reduce((acc, v) => acc + Math.max(0, v), 0) || 1;
      const cx = safeW * (chart.showLegend ? 0.36 : 0.5);
      const cy = padT + (safeH - padT - 10) / 2;
      const r = Math.max(16, Math.min(safeW * 0.28, (safeH - padT - 18) / 2));
      const innerR = chart.chartType === 'doughnut' ? r * 0.52 : 0;
      let accAng = -Math.PI / 2 + ((chart.firstSliceAng ?? 0) * Math.PI) / 180;
      s0.values.forEach((rawV, idx) => {
        const v = Math.max(0, rawV);
        if (v <= 0) return;
        const frac = v / total;
        const start = accAng;
        const end = accAng + frac * Math.PI * 2;
        accAng = end;
        const color = s0.pointColors?.[idx] ?? SLIDE_CHART_PALETTE[idx % SLIDE_CHART_PALETTE.length];
        const large = end - start > Math.PI ? 1 : 0;
        const x1 = cx + Math.cos(start) * r;
        const y1 = cy + Math.sin(start) * r;
        const x2 = cx + Math.cos(end) * r;
        const y2 = cy + Math.sin(end) * r;
        const d =
          frac >= 0.9999
            ? `M ${cx - r} ${cy} A ${r} ${r} 0 1 0 ${cx + r} ${cy} A ${r} ${r} 0 1 0 ${cx - r} ${cy} Z`
            : innerR > 0
              ? `M ${x1.toFixed(1)} ${y1.toFixed(1)} A ${r} ${r} 0 ${large} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} L ${(cx + Math.cos(end) * innerR).toFixed(1)} ${(cy + Math.sin(end) * innerR).toFixed(1)} A ${innerR} ${innerR} 0 ${large} 0 ${(cx + Math.cos(start) * innerR).toFixed(1)} ${(cy + Math.sin(start) * innerR).toFixed(1)} Z`
              : `M ${cx} ${cy} L ${x1.toFixed(1)} ${y1.toFixed(1)} A ${r} ${r} 0 ${large} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} Z`;
        parts.push(`<path d="${d}" fill="${escapeHtml(color)}" stroke="#ffffff" stroke-width="1"/>`);
      });
    }
  } else {
    const catCount = Math.max(1, chart.categories.length);
    let maxVal = chart.valMax ?? 1;
    let minVal = chart.valMin ?? 0;
    for (const s of chart.series) {
      for (const v of s.values) {
        if (v > maxVal) maxVal = v;
        if (v < minVal) minVal = v;
      }
    }
    const span = Math.max(1e-6, maxVal - minVal);
    const valToY = (v: number) => padT + plotH - ((v - minVal) / span) * plotH;
    const zeroY = valToY(0);
    const gridColor = escapeHtml(chart.gridColor ?? '#e2e8f0');

    for (let t = 0; t <= 4; t++) {
      const gy = padT + (plotH * t) / 4;
      const tick = maxVal - (span * t) / 4;
      parts.push(
        `<line x1="${padL}" y1="${gy.toFixed(1)}" x2="${padL + plotW}" y2="${gy.toFixed(1)}" stroke="${gridColor}" stroke-width="0.8"/>`,
        `<text x="${padL - 5}" y="${(gy + 3).toFixed(1)}" text-anchor="end" font-size="9" fill="${escapeHtml(chart.valLabelColor ?? '#64748b')}">${escapeHtml(formatCompactChartVal(tick))}</text>`,
      );
    }

    const step = plotW / catCount;
    chart.categories.forEach((cat, idx) => {
      const cx = padL + idx * step + step / 2;
      parts.push(
        `<text x="${cx.toFixed(1)}" y="${padT + plotH + 14}" text-anchor="middle" font-size="9" fill="${escapeHtml(chart.catLabelColor ?? '#334155')}">${escapeHtml(cat.slice(0, 8))}</text>`,
      );
    });

    if (chart.chartType === 'line' || chart.chartType === 'area') {
      chart.series.forEach((s, sIdx) => {
        const color = escapeHtml(s.color ?? SLIDE_CHART_PALETTE[sIdx % SLIDE_CHART_PALETTE.length]);
        const pts = chart.categories.map((_, i) => ({
          x: padL + i * step + step / 2,
          y: valToY(s.values[i] ?? 0),
        }));
        if (chart.chartType === 'area' && pts.length >= 2) {
          const areaD =
            `M ${pts[0].x.toFixed(1)} ${zeroY.toFixed(1)} ` +
            pts.map((p) => `L ${p.x.toFixed(1)} ${p.y.toFixed(1)}`).join(' ') +
            ` L ${pts[pts.length - 1].x.toFixed(1)} ${zeroY.toFixed(1)} Z`;
          parts.push(`<path d="${areaD}" fill="${color}" fill-opacity="0.16"/>`);
        }
        if (pts.length >= 2) {
          const d = pts.map((p, idx) => `${idx === 0 ? 'M' : 'L'} ${p.x.toFixed(1)} ${p.y.toFixed(1)}`).join(' ');
          parts.push(`<path d="${d}" fill="none" stroke="${color}" stroke-width="2"/>`);
        }
        pts.forEach((p) => {
          parts.push(`<circle cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="2.8" fill="${color}" stroke="#ffffff" stroke-width="0.9"/>`);
        });
      });
    } else if (chart.chartType === 'bar') {
      const rowStep = plotH / catCount;
      const barH = Math.max(4, (rowStep * 0.7) / Math.max(1, chart.series.length));
      chart.series.forEach((s, sIdx) => {
        const color = escapeHtml(s.color ?? SLIDE_CHART_PALETTE[sIdx % SLIDE_CHART_PALETTE.length]);
        for (let i = 0; i < catCount; i++) {
          const v = Math.max(0, s.values[i] ?? 0);
          const bw = (v / Math.max(1, maxVal)) * plotW;
          const by = padT + i * rowStep + sIdx * barH + 2;
          parts.push(`<rect x="${padL}" y="${by.toFixed(1)}" width="${Math.max(1, bw).toFixed(1)}" height="${Math.max(2, barH - 1).toFixed(1)}" rx="2" fill="${color}"/>`);
        }
      });
    } else {
      const groupW = Math.min(step * 0.72, 46);
      const barW = Math.max(4, groupW / Math.max(1, chart.series.length) - 2);
      chart.series.forEach((s, sIdx) => {
        const color = escapeHtml(s.color ?? SLIDE_CHART_PALETTE[sIdx % SLIDE_CHART_PALETTE.length]);
        for (let i = 0; i < catCount; i++) {
          const v = s.values[i] ?? 0;
          const bx = padL + i * step + (step - groupW) / 2 + sIdx * (barW + 2);
          const vy = valToY(v);
          const topY = Math.min(vy, zeroY);
          const bh = Math.max(1, Math.abs(zeroY - vy));
          parts.push(`<rect x="${bx.toFixed(1)}" y="${topY.toFixed(1)}" width="${barW.toFixed(1)}" height="${bh.toFixed(1)}" rx="2" fill="${color}"/>`);
        }
      });
    }
  }

  parts.push('</svg>');
  return parts.join('');
}

function renderSlideElementHtml(el: SlideElementData, uidPrefix: string): string {
  const cleanId = `${uidPrefix}_${el.id.replace(/[^a-zA-Z0-9_-]/g, '')}`;
  const transforms: string[] = [];
  if (el.rotation) transforms.push(`rotate(${el.rotation}deg)`);
  if (el.type !== 'line') {
    if (el.flipH) transforms.push('scaleX(-1)');
    if (el.flipV) transforms.push('scaleY(-1)');
  }

  // 1. Line / Connector
  if (el.type === 'line') {
    const boxW = Math.max(el.w, 1);
    const boxH = Math.max(el.h, 1);
    const strokeColor = escapeHtml(el.borderColor ?? '#64748B');
    const strokeWidth = el.borderWidth ?? 1;
    const dash = borderDashToSvg(el.borderDash, strokeWidth);
    const markerId = `${cleanId}_arr`;
    const evaluatedConnector =
      el.presetGeom && el.presetGeom !== 'line' && el.presetGeom !== 'straightConnector1'
        ? evaluatePresetGeometry(el.presetGeom, boxW, boxH, el.adjustValues)
        : null;
    const lineTransforms = [...transforms];
    if (evaluatedConnector) {
      if (el.flipH) lineTransforms.push('scaleX(-1)');
      if (el.flipV) lineTransforms.push('scaleY(-1)');
    }
    const defs =
      el.lineStartArrow || el.lineEndArrow
        ? `<defs><marker id="${markerId}" viewBox="0 0 10 10" refX="8.5" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse"><path d="M 0 1.2 L 9.5 5 L 0 8.8 z" fill="${strokeColor}"/></marker></defs>`
        : '';

    const shapeSvg = evaluatedConnector
      ? evaluatedConnector.paths
          .map((p, idx) => {
            const ms = idx === 0 && el.lineStartArrow ? ` marker-start="url(#${markerId})"` : '';
            const me =
              idx === evaluatedConnector.paths.length - 1 && el.lineEndArrow
                ? ` marker-end="url(#${markerId})"`
                : '';
            return `<path d="${p.d}" fill="none" stroke="${strokeColor}" stroke-width="${strokeWidth}"${dash ? ` stroke-dasharray="${dash}"` : ''} stroke-linecap="round" stroke-linejoin="round"${ms}${me}/>`;
          })
          .join('')
      : `<line x1="${el.flipH ? el.w : 0}" y1="${el.flipV ? el.h : 0}" x2="${el.flipH ? 0 : el.w}" y2="${el.flipV ? 0 : el.h}" stroke="${strokeColor}" stroke-width="${strokeWidth}"${dash ? ` stroke-dasharray="${dash}"` : ''} stroke-linecap="round"${el.lineStartArrow ? ` marker-start="url(#${markerId})"` : ''}${el.lineEndArrow ? ` marker-end="url(#${markerId})"` : ''}/>`;

    return `<div class="slide-p-el" style="left:${el.x}px;top:${el.y}px;width:${Math.max(boxW, 4)}px;height:${Math.max(boxH, 4)}px;${el.opacity !== undefined ? `opacity:${el.opacity};` : ''}${lineTransforms.length > 0 ? `transform:${lineTransforms.join(' ')};` : ''}">
      <svg width="${boxW}" height="${boxH}" viewBox="0 0 ${boxW} ${boxH}" style="overflow:visible;display:block;">${defs}${shapeSvg}</svg>
    </div>`;
  }

  // 2. Image
  if (el.type === 'image' && el.imageUrl) {
    const imgRadius =
      el.shapeKind === 'ellipse'
        ? '50%'
        : el.borderRadius
          ? `${el.borderRadius}px`
          : undefined;
    const clipGeom =
      el.presetGeom && !CSS_NATIVE_PRESETS.has(el.presetGeom)
        ? evaluatePresetGeometry(el.presetGeom, el.w, el.h, el.adjustValues)
        : null;
    const clipCss = clipGeom?.paths[0]?.d ? `clip-path:path('${clipGeom.paths[0].d}');` : '';
    const crop = el.imageCrop;
    let imgStyle: string;
    if (crop) {
      const visW = Math.max(0.02, 1 - crop.left - crop.right);
      const visH = Math.max(0.02, 1 - crop.top - crop.bottom);
      imgStyle = `position:absolute;width:${(100 / visW).toFixed(4)}%;height:${(100 / visH).toFixed(4)}%;left:${((-crop.left / visW) * 100).toFixed(4)}%;top:${((-crop.top / visH) * 100).toFixed(4)}%;max-width:none;max-height:none;object-fit:fill;display:block;`;
    } else {
      imgStyle = `width:100%;height:100%;object-fit:${el.imageFit ?? 'fill'};display:block;${imgRadius && !clipCss ? `border-radius:${imgRadius};` : ''}`;
    }

    const boxStyle = [
      `left:${el.x}px`,
      `top:${el.y}px`,
      `width:${el.w}px`,
      `height:${el.h}px`,
      'overflow:hidden',
      el.bgColor ? `background-color:${escapeHtml(el.bgColor)}` : '',
      imgRadius ? `border-radius:${imgRadius}` : '',
      el.borderColor
        ? `border:${el.borderWidth ?? 1}px ${el.borderDash ?? 'solid'} ${escapeHtml(el.borderColor)}`
        : '',
      el.shadow ? `box-shadow:${escapeHtml(el.shadow)}` : '',
      el.opacity !== undefined ? `opacity:${el.opacity}` : '',
      transforms.length > 0 ? `transform:${transforms.join(' ')}` : '',
    ]
      .filter(Boolean)
      .join(';');

    return `<div class="slide-p-el" style="${boxStyle}">
      <div style="position:relative;width:100%;height:100%;overflow:hidden;${clipCss}">
        <img src="${escapeHtml(el.imageUrl)}" alt="" style="${imgStyle}" />
      </div>
    </div>`;
  }

  // 3. Chart
  if (el.type === 'chart' && el.chart) {
    const boxStyle = [
      `left:${el.x}px`,
      `top:${el.y}px`,
      `width:${el.w}px`,
      `height:${el.h}px`,
      el.borderColor ? `border:1px solid ${escapeHtml(el.borderColor)}` : '',
      el.shadow ? `box-shadow:${escapeHtml(el.shadow)}` : '',
      el.opacity !== undefined ? `opacity:${el.opacity}` : '',
      transforms.length > 0 ? `transform:${transforms.join(' ')}` : '',
    ]
      .filter(Boolean)
      .join(';');
    return `<div class="slide-p-el" style="${boxStyle}">${renderSlideChartSvgHtml(el.chart, el.w, el.h)}</div>`;
  }

  // 4. Table
  if (el.type === 'table' && el.table) {
    const tbl = el.table;
    const totalW = tbl.colWidths.reduce((a, b) => a + b, 0) || 1;
    const colgroup =
      tbl.colWidths.length > 0
        ? `<colgroup>${tbl.colWidths.map((cw) => `<col style="width:${((cw / totalW) * 100).toFixed(3)}%;"/>`).join('')}</colgroup>`
        : '';
    const rowsHtml = tbl.rows
      .map((row, rIdx) => {
        const rh = tbl.rowHeights[rIdx] ? ` style="height:${tbl.rowHeights[rIdx]}px;"` : '';
        const tds = row
          .map((cell) => {
            if (cell.hidden) return '';
            const hasSides = Boolean(
              cell.borderTop || cell.borderRight || cell.borderBottom || cell.borderLeft,
            );
            const pad = cell.padding
              ? `${cell.padding[0]}px ${cell.padding[1]}px ${cell.padding[2]}px ${cell.padding[3]}px`
              : '3px 6px';
            const tdStyle = [
              cell.bgColor ? `background-color:${escapeHtml(cell.bgColor)}` : '',
              `border-top:${hasSides ? formatSlideTableBorder(cell.borderTop, undefined) : `0.75px solid ${cell.borderColor ?? '#CBD5E1'}`}`,
              `border-right:${hasSides ? formatSlideTableBorder(cell.borderRight, undefined) : `0.75px solid ${cell.borderColor ?? '#CBD5E1'}`}`,
              `border-bottom:${hasSides ? formatSlideTableBorder(cell.borderBottom, undefined) : `0.75px solid ${cell.borderColor ?? '#CBD5E1'}`}`,
              `border-left:${hasSides ? formatSlideTableBorder(cell.borderLeft, undefined) : `0.75px solid ${cell.borderColor ?? '#CBD5E1'}`}`,
              `padding:${pad}`,
              `vertical-align:${cell.valign ?? 'middle'}`,
            ]
              .filter(Boolean)
              .join(';');
            const inner =
              cell.paragraphs && cell.paragraphs.length > 0
                ? renderSlideParagraphsHtml(cell.paragraphs, '#0F172A', 11)
                : `<span style="font-size:11px;color:#0F172A;">${escapeHtml(cell.text)}</span>`;
            return `<td${cell.colSpan && cell.colSpan > 1 ? ` colspan="${cell.colSpan}"` : ''}${cell.rowSpan && cell.rowSpan > 1 ? ` rowspan="${cell.rowSpan}"` : ''} style="${tdStyle}">${inner}</td>`;
          })
          .join('');
        return `<tr${rh}>${tds}</tr>`;
      })
      .join('');

    const boxStyle = [
      `left:${el.x}px`,
      `top:${el.y}px`,
      `width:${el.w}px`,
      `height:${el.h}px`,
      el.shadow ? `box-shadow:${escapeHtml(el.shadow)}` : '',
      el.opacity !== undefined ? `opacity:${el.opacity}` : '',
      transforms.length > 0 ? `transform:${transforms.join(' ')}` : '',
    ]
      .filter(Boolean)
      .join(';');

    return `<div class="slide-p-el" style="${boxStyle}">
      <table class="slide-p-table">${colgroup}<tbody>${rowsHtml}</tbody></table>
    </div>`;
  }

  // 5. Shapes, Cards, Titles, Text Boxes
  const isCustomPath = el.shapeKind === 'custom' && Boolean(el.customSvgPath && el.customSvgViewBox);
  const evaluatedPreset =
    !isCustomPath && el.presetGeom && !CSS_NATIVE_PRESETS.has(el.presetGeom)
      ? evaluatePresetGeometry(el.presetGeom, el.w, el.h, el.adjustValues)
      : null;
  const isPresetSvg = Boolean(evaluatedPreset && evaluatedPreset.paths.length > 0);
  const isPolygon = !isPresetSvg && Boolean(el.shapeKind && POLYGON_SHAPES.has(el.shapeKind));
  const isSvgShape = isPresetSvg || isPolygon || isCustomPath;

  let padTuple: [number, number, number, number] = el.padding
    ? [el.padding[0], el.padding[1], el.padding[2], el.padding[3]]
    : el.type === 'card'
      ? [10, 14, 10, 14]
      : el.bgColor || el.bgGradient || el.borderColor
        ? [4, 8, 4, 8]
        : [2, 4, 2, 4];
  if (
    isPresetSvg &&
    evaluatedPreset?.textRect &&
    el.presetGeom &&
    TEXT_RECT_INSET_PRESET_RE.test(el.presetGeom)
  ) {
    const tr = evaluatedPreset.textRect;
    if (tr.right - tr.left >= el.w * 0.35 && tr.bottom - tr.top >= el.h * 0.35) {
      padTuple = [
        Math.max(padTuple[0], Math.round(tr.top * 10) / 10),
        Math.max(padTuple[1], Math.round((el.w - tr.right) * 10) / 10),
        Math.max(padTuple[2], Math.round((el.h - tr.bottom) * 10) / 10),
        Math.max(padTuple[3], Math.round(tr.left * 10) / 10),
      ];
    }
  }

  const justifyContent =
    el.valign === 'middle' ? 'center' : el.valign === 'bottom' ? 'flex-end' : 'flex-start';
  const computedRadius =
    el.shapeKind === 'ellipse'
      ? '50%'
      : el.borderRadius !== undefined
        ? `${el.borderRadius}px`
        : !el.shapeKind && el.bgColor
          ? '10px'
          : '0px';

  const strokeW = el.borderColor ? (el.borderWidth ?? 1) : 0;
  const svgDash = borderDashToSvg(el.borderDash, strokeW || 1);
  const gradId = `${cleanId}_grad`;
  const gradDef = isSvgShape ? parseSvgGradientDef(gradId, el.bgGradient) : '';
  const hasGrad = Boolean(gradDef);

  let svgBackdropHtml = '';
  if (isPresetSvg && evaluatedPreset) {
    const patId = `${cleanId}_pat`;
    const patDef = el.imageUrl
      ? `<pattern id="${patId}" width="100%" height="100%" patternContentUnits="objectBoundingBox"><image href="${escapeHtml(el.imageUrl)}" width="1" height="1" preserveAspectRatio="none"/></pattern>`
      : '';
    const paths = evaluatedPreset.paths
      .map((p) => {
        const fill =
          p.fillMode === 'none'
            ? 'none'
            : el.imageUrl && p.fillMode === 'norm'
              ? `url(#${patId})`
              : hasGrad && p.fillMode === 'norm'
                ? `url(#${gradId})`
                : applyDrawingMlFillShade(el.bgColor, p.fillMode);
        const stroke = p.stroke && el.borderColor ? escapeHtml(el.borderColor) : 'none';
        return `<path d="${p.d}" fill="${escapeHtml(fill)}" stroke="${stroke}" stroke-width="${p.stroke ? strokeW : 0}"${p.stroke && svgDash ? ` stroke-dasharray="${svgDash}"` : ''} stroke-linejoin="miter"/>`;
      })
      .join('');
    svgBackdropHtml = `<svg class="slide-p-svg-bg" width="${el.w}" height="${el.h}" viewBox="0 0 ${Math.max(1, el.w)} ${Math.max(1, el.h)}">${gradDef || patDef ? `<defs>${gradDef}${patDef}</defs>` : ''}${paths}</svg>`;
  } else if (isPolygon && el.shapeKind) {
    const fill = hasGrad ? `url(#${gradId})` : (el.bgColor ?? 'transparent');
    svgBackdropHtml = `<svg class="slide-p-svg-bg" width="${el.w}" height="${el.h}" viewBox="0 0 ${Math.max(1, el.w)} ${Math.max(1, el.h)}">${gradDef ? `<defs>${gradDef}</defs>` : ''}<polygon points="${getPolygonPointsPx(el.shapeKind, el.w, el.h, strokeW / 2)}" fill="${escapeHtml(fill)}" stroke="${escapeHtml(el.borderColor ?? 'none')}" stroke-width="${strokeW}"${svgDash ? ` stroke-dasharray="${svgDash}"` : ''}/></svg>`;
  } else if (isCustomPath && el.customSvgPath && el.customSvgViewBox) {
    const fill = hasGrad ? `url(#${gradId})` : (el.bgColor ?? 'transparent');
    svgBackdropHtml = `<svg class="slide-p-svg-bg" viewBox="0 0 ${el.customSvgViewBox[0]} ${el.customSvgViewBox[1]}" preserveAspectRatio="none">${gradDef ? `<defs>${gradDef}</defs>` : ''}<path d="${escapeHtml(el.customSvgPath)}" fill="${escapeHtml(fill)}" stroke="${escapeHtml(el.borderColor ?? 'none')}" stroke-width="${strokeW}"${svgDash ? ` stroke-dasharray="${svgDash}"` : ''} vector-effect="non-scaling-stroke"/></svg>`;
  }

  let textInnerHtml = '';
  const orientationCss =
    el.textOrientation && el.textOrientation !== 'horizontal'
      ? `writing-mode:${el.textOrientation};text-orientation:mixed;`
      : '';
  if (el.paragraphs && el.paragraphs.length > 0) {
    textInnerHtml = `<div class="slide-p-text" style="${el.noWrap ? 'white-space:nowrap;' : ''}${el.textShadow ? `text-shadow:${escapeHtml(el.textShadow)};` : ''}${orientationCss}">${renderSlideParagraphsHtml(el.paragraphs, el.textColor ?? '#0F172A', el.fontSize ?? 14, el.fontScale ?? 1)}</div>`;
  } else if (el.content) {
    const ff = composeMetricSlideFontFamily(el.fontFamily);
    const tCss = [
      `color:${escapeHtml(el.textColor ?? '#0F172A')}`,
      `font-size:${el.fontSize ?? 16}px`,
      `font-weight:${el.bold ? 700 : 400}`,
      `font-style:${el.italic ? 'italic' : 'normal'}`,
      `text-align:${el.align ?? 'left'}`,
      ff ? `font-family:${escapeHtml(ff)}` : '',
      el.textShadow ? `text-shadow:${escapeHtml(el.textShadow)}` : '',
      'line-height:1.22',
      `white-space:${el.noWrap ? 'nowrap' : 'pre-wrap'}`,
      orientationCss,
    ]
      .filter(Boolean)
      .join(';');
    textInnerHtml = `<div class="slide-p-text" style="${tCss}">${escapeHtml(el.content)}</div>`;
  }

  const boxStyle = [
    `left:${el.x}px`,
    `top:${el.y}px`,
    `width:${el.w}px`,
    `height:${el.h}px`,
    `background-color:${isSvgShape ? 'transparent' : escapeHtml(el.bgColor ?? 'transparent')}`,
    !isSvgShape && el.imageUrl
      ? `background-image:url('${escapeHtml(el.imageUrl)}');background-size:100% 100%`
      : !isSvgShape && el.bgGradient
        ? `background-image:${escapeHtml(el.bgGradient)}`
        : '',
    !isSvgShape && el.borderColor
      ? `border:${el.borderWidth ?? 1}px ${el.borderDash ?? 'solid'} ${escapeHtml(el.borderColor)}`
      : '',
    !isSvgShape ? `border-radius:${computedRadius}` : '',
    !isSvgShape && el.shadow ? `box-shadow:${escapeHtml(el.shadow)}` : '',
    el.opacity !== undefined ? `opacity:${el.opacity}` : '',
    transforms.length > 0 ? `transform:${transforms.join(' ')}` : '',
    `padding:${el.content || (el.paragraphs && el.paragraphs.length > 0) ? `${padTuple[0]}px ${padTuple[1]}px ${padTuple[2]}px ${padTuple[3]}px` : '0px'}`,
    'display:flex',
    'flex-direction:column',
    `justify-content:${justifyContent}`,
  ]
    .filter(Boolean)
    .join(';');

  return `<div class="slide-p-el" style="${boxStyle}">${svgBackdropHtml}${textInnerHtml}</div>`;
}

function renderScaledSlideCanvasHtml(
  slide: SlidePageData,
  slideIdx: number,
  totalSlides: number,
  targetWpx: number,
  targetHpx: number,
  settings: PrintSettings,
): string {
  const slideW = slide.slideWidth ?? 960;
  const slideH = slide.slideHeight ?? 540;
  const fitRatio = Math.min(targetWpx / slideW, targetHpx / slideH);
  const boxW = Math.round(slideW * fitRatio * 100) / 100;
  const boxH = Math.round(slideH * fitRatio * 100) / 100;

  const bgStyles: string[] = [
    `width:${slideW}px`,
    `height:${slideH}px`,
    `transform:scale(${fitRatio.toFixed(6)})`,
    'transform-origin:top left',
  ];
  if (settings.printBackground) {
    bgStyles.push(`background-color:${escapeHtml(slide.background || '#FFFFFF')}`);
    if (slide.backgroundImageUrl) {
      bgStyles.push(
        `background-image:url('${escapeHtml(slide.backgroundImageUrl)}')`,
        'background-size:cover',
        'background-position:center',
      );
    } else if (slide.backgroundGradient) {
      bgStyles.push(`background-image:${escapeHtml(slide.backgroundGradient)}`);
    }
  } else {
    bgStyles.push('background-color:#FFFFFF');
  }

  const elementsHtml = (slide.elements ?? [])
    .map((el) => renderSlideElementHtml(el, `s${slideIdx}`))
    .join('');

  const slideNumBadge = settings.pptShowSlideNumber
    ? `<div class="slide-p-num-badge">${slideIdx + 1} / ${totalSlides}</div>`
    : '';

  return `<div class="slide-p-viewport" style="width:${boxW}px;height:${boxH}px;">
    <div class="slide-p-stage" style="${bgStyles.join(';')}">
      ${elementsHtml}
      ${slideNumBadge}
    </div>
  </div>`;
}

function buildPptCss(): string {
  return `
  .slide-p-viewport {
    position: relative;
    overflow: hidden;
    flex-shrink: 0;
  }
  .slide-p-stage {
    position: relative;
    overflow: hidden;
    font-family: ${PRINT_FONT_STACK};
  }
  .slide-p-el {
    position: absolute;
    box-sizing: border-box;
  }
  .slide-p-svg-bg {
    position: absolute;
    inset: 0;
    width: 100%;
    height: 100%;
    overflow: visible;
    pointer-events: none;
  }
  .slide-p-text {
    position: relative;
    z-index: 1;
    width: 100%;
    word-break: break-word;
  }
  .slide-p-para {
    margin: 0;
  }
  .slide-p-table {
    width: 100%;
    height: 100%;
    border-collapse: collapse;
    table-layout: fixed;
  }
  .slide-p-num-badge {
    position: absolute;
    right: 16px;
    bottom: 12px;
    padding: 2px 8px;
    border-radius: 99px;
    background: rgba(15, 23, 42, 0.56);
    color: #ffffff;
    font-size: 11px;
    font-weight: 600;
    z-index: 50;
  }
  .ppt-page {
    position: relative;
    background: #ffffff;
    display: flex;
    flex-direction: column;
    overflow: hidden;
    page-break-after: always;
    break-after: page;
  }
  .ppt-page:last-child {
    page-break-after: auto;
    break-after: auto;
  }
  .ppt-layout-1-slide {
    flex: 1;
    display: flex;
    align-items: center;
    justify-content: center;
    background: #ffffff;
  }
  .ppt-layout-2-handout {
    flex: 1;
    display: flex;
    flex-direction: column;
    align-items: center;
    justify-content: space-evenly;
    gap: 16px;
  }
  .ppt-layout-4-handout {
    flex: 1;
    display: grid;
    grid-template-columns: repeat(2, 1fr);
    grid-template-rows: repeat(2, 1fr);
    gap: 14px;
    align-items: center;
    justify-items: center;
  }
  .ppt-handout-card {
    display: flex;
    flex-direction: column;
    align-items: center;
    gap: 5px;
  }
  .ppt-handout-frame {
    border: 1px solid #cbd5e1;
    box-shadow: 0 2px 6px rgba(15, 23, 42, 0.08);
    background: #ffffff;
  }
  .ppt-handout-caption {
    width: 100%;
    display: flex;
    align-items: center;
    justify-content: space-between;
    font-size: 9.5pt;
    color: #475569;
  }
  .ppt-handout-caption strong {
    font-weight: 600;
    color: #0f172a;
    max-width: 80%;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
  }
  .ppt-layout-notes {
    flex: 1;
    display: flex;
    flex-direction: column;
    gap: 16px;
    align-items: center;
  }
  .ppt-notes-box {
    width: 100%;
    flex: 1;
    border: 1px solid #cbd5e1;
    border-radius: 6px;
    padding: 12px 16px;
    background: #ffffff;
    display: flex;
    flex-direction: column;
    gap: 8px;
  }
  .ppt-notes-title {
    font-size: 10pt;
    font-weight: 700;
    color: #334155;
    padding-bottom: 6px;
    border-bottom: 1px solid #e2e8f0;
    display: flex;
    justify-content: space-between;
  }
  .ppt-notes-body {
    flex: 1;
    font-size: 10pt;
    line-height: 26px;
    color: #1e293b;
    white-space: pre-wrap;
    word-break: break-word;
    background-image: repeating-linear-gradient(
      to bottom,
      transparent 0px,
      transparent 25px,
      #edf2f7 25px,
      #edf2f7 26px
    );
  }
  .ppt-notes-empty {
    color: #94a3b8;
    font-style: italic;
  }`;
}

function buildPptHtml(
  source: Extract<PrintDocumentSource, { docType: 'slide' }>,
  settings: PrintSettings,
  target: 'server-pdf' | 'client-zero-url' | 'preview',
): string {
  const slides = source.slides.length > 0 ? source.slides : [];
  const isFullBleed = settings.pptLayout === '1-slide';
  const paper = getPaperDimensionsMm(settings.paperSize, settings.orientation);
  const effectiveMargin = isFullBleed
    ? getMarginMm('none')
    : target === 'server-pdf'
      ? getServerMarginMm(settings.margins, settings.showHeaderFooter)
      : getMarginMm(settings.margins);
  const paperWpx = mmToPx(paper.width);
  const paperHpx = mmToPx(paper.height);
  const padT = mmToPx(effectiveMargin.top);
  const padR = mmToPx(effectiveMargin.right);
  const padB = mmToPx(effectiveMargin.bottom);
  const padL = mmToPx(effectiveMargin.left);

  // Subtract small safety epsilon on page height to prevent blank trailing overflow pages in Chromium
  const serverScaleGuard = target === 'server-pdf' && !isFullBleed ? Math.max(1, clampScale(settings.scale)) : 1;
  const pageBoxW =
    target === 'server-pdf' ? Math.max(200, (paperWpx - padL - padR) / serverScaleGuard) : paperWpx;
  const pageBoxH =
    target === 'server-pdf'
      ? Math.max(200, (paperHpx - padT - padB) / serverScaleGuard - 4)
      : Math.max(200, paperHpx - 1);

  const hfReserve = !isFullBleed && settings.showHeaderFooter && target !== 'server-pdf' ? 56 : 0;
  const innerW = Math.max(
    180,
    target === 'server-pdf' ? pageBoxW : pageBoxW - padL - padR,
  );
  const innerH = Math.max(
    160,
    (target === 'server-pdf' ? pageBoxH : pageBoxH - padT - padB) - hfReserve,
  );

  const pageGroups: SlidePageData[][] = [];
  if (settings.pptLayout === '2-handout') {
    for (let i = 0; i < slides.length; i += 2) pageGroups.push(slides.slice(i, i + 2));
  } else if (settings.pptLayout === '4-handout') {
    for (let i = 0; i < slides.length; i += 4) pageGroups.push(slides.slice(i, i + 4));
  } else {
    for (const s of slides) pageGroups.push([s]);
  }

  const totalPages = Math.max(1, pageGroups.length);
  const totalSlides = slides.length;
  const watermarkHtml = buildWatermarkMarkup(settings.watermarkText);

  const renderedPages = pageGroups.map((group, pageIdx) => {
    let bodyInner = '';
    if (settings.pptLayout === '1-slide') {
      const s = group[0];
      const slideIdx = slides.indexOf(s);
      bodyInner = `<div class="ppt-layout-1-slide">${renderScaledSlideCanvasHtml(
        s,
        slideIdx,
        totalSlides,
        innerW,
        innerH,
        settings,
      )}</div>`;
    } else if (settings.pptLayout === '2-handout') {
      const slotW = innerW - 8;
      const slotH = Math.max(100, (innerH - 56) / 2);
      const cards = group
        .map((s) => {
          const idx = slides.indexOf(s);
          return `<div class="ppt-handout-card">
            <div class="ppt-handout-frame">${renderScaledSlideCanvasHtml(s, idx, totalSlides, slotW, slotH, settings)}</div>
            <div class="ppt-handout-caption"><strong>${escapeHtml(s.title || `幻灯片 ${idx + 1}`)}</strong><span>#${idx + 1}</span></div>
          </div>`;
        })
        .join('');
      bodyInner = `<div class="ppt-layout-2-handout">${cards}</div>`;
    } else if (settings.pptLayout === '4-handout') {
      const slotW = Math.max(120, (innerW - 28) / 2);
      const slotH = Math.max(80, (innerH - 72) / 2);
      const cards = group
        .map((s) => {
          const idx = slides.indexOf(s);
          return `<div class="ppt-handout-card">
            <div class="ppt-handout-frame">${renderScaledSlideCanvasHtml(s, idx, totalSlides, slotW, slotH, settings)}</div>
            <div class="ppt-handout-caption"><strong>${escapeHtml(s.title || `幻灯片 ${idx + 1}`)}</strong><span>#${idx + 1}</span></div>
          </div>`;
        })
        .join('');
      bodyInner = `<div class="ppt-layout-4-handout">${cards}</div>`;
    } else {
      // 'notes' layout
      const s = group[0];
      const idx = slides.indexOf(s);
      const slideSlotH = Math.max(140, innerH * 0.52);
      const noteText = s.notes?.trim() ?? '';
      bodyInner = `<div class="ppt-layout-notes">
        <div class="ppt-handout-frame">${renderScaledSlideCanvasHtml(s, idx, totalSlides, innerW - 8, slideSlotH, settings)}</div>
        <div class="ppt-notes-box">
          <div class="ppt-notes-title">
            <span>演讲者备注 · ${escapeHtml(s.title || `幻灯片 ${idx + 1}`)}</span>
            <span>第 ${idx + 1} / ${totalSlides} 页</span>
          </div>
          <div class="ppt-notes-body">${
            noteText
              ? escapeHtml(noteText)
              : '<span class="ppt-notes-empty">（无演讲者备注）</span>'
          }</div>
        </div>
      </div>`;
    }

    const showLocalHf = !isFullBleed && settings.showHeaderFooter && target !== 'server-pdf';
    const headerBar = showLocalHf
      ? `<div class="preview-hf-header"><span>${escapeHtml(settings.headerText)}</span><span>${escapeHtml(new Date().toLocaleDateString('zh-CN'))}</span></div>`
      : '';
    const footerBar = showLocalHf
      ? `<div class="preview-hf-footer"><span>${escapeHtml(settings.footerText)}</span><span>${escapeHtml(formatPreviewPageNumber(settings.pageNumberFormat, pageIdx + 1, totalPages))}</span></div>`
      : '';

    if (target === 'preview') {
      return `<div class="preview-paper-sheet is-fixed-page">
        ${watermarkHtml}
        <div style="flex:1;display:flex;flex-direction:column;padding:${Math.round(padT)}px ${Math.round(padR)}px ${Math.round(padB)}px ${Math.round(padL)}px;position:relative;z-index:1;">
          ${headerBar}
          ${bodyInner}
          ${footerBar}
        </div>
      </div>`;
    }

    const pageInlineStyle =
      target === 'server-pdf'
        ? `width:${Math.round(pageBoxW)}px;height:${Math.round(pageBoxH)}px;`
        : `width:${paper.width}mm;height:${paper.height}mm;padding:${effectiveMargin.top}mm ${effectiveMargin.right}mm ${effectiveMargin.bottom}mm ${effectiveMargin.left}mm;`;

    return `<section class="ppt-page" style="${pageInlineStyle}">
      ${headerBar}
      ${bodyInner}
      ${footerBar}
    </section>`;
  });

  const bgAdjust = settings.printBackground || isFullBleed ? 'exact' : 'economy';

  if (target === 'preview') {
    return `<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8" />
<title>${escapeHtml(source.docTitle || '演示文稿预览')}</title>
<style>
  * { box-sizing: border-box; }
  ${buildPreviewDeskCss(paper.width, paper.height)}
  ${buildPptCss()}
  ${buildWatermarkCss(true)}
</style>
</head>
<body>
  <div class="preview-desk">${renderedPages.join('')}</div>
</body>
</html>`;
  }

  if (target === 'client-zero-url') {
    return `<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8" />
<title>${escapeHtml(source.docTitle || '演示文稿')}</title>
<style>
  @page { size: ${paper.width}mm ${paper.height}mm; margin: 0 !important; }
  * { box-sizing: border-box; }
  html, body {
    margin: 0;
    padding: 0;
    background: #ffffff;
    color: #0f172a;
    font-family: ${PRINT_FONT_STACK};
    -webkit-print-color-adjust: ${bgAdjust};
    print-color-adjust: ${bgAdjust};
  }
  .preview-hf-header {
    display: flex;
    align-items: center;
    justify-content: space-between;
    font-size: 9pt;
    color: #64748b;
    padding-bottom: 5px;
    margin-bottom: 10px;
    border-bottom: 1px solid #e2e8f0;
  }
  .preview-hf-footer {
    display: flex;
    align-items: center;
    justify-content: space-between;
    font-size: 9pt;
    color: #64748b;
    padding-top: 5px;
    margin-top: 10px;
    border-top: 1px solid #e2e8f0;
  }
  ${buildPptCss()}
  ${buildWatermarkCss(false)}
</style>
</head>
<body>
  ${watermarkHtml}
  ${renderedPages.join('')}
</body>
</html>`;
  }

  // target === 'server-pdf'
  return `<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8" />
<title>${escapeHtml(source.docTitle || '演示文稿')}</title>
<style>
  * { box-sizing: border-box; }
  html, body {
    margin: 0;
    padding: 0;
    background: #ffffff;
    color: #0f172a;
    font-family: ${PRINT_FONT_STACK};
    -webkit-print-color-adjust: ${bgAdjust};
    print-color-adjust: ${bgAdjust};
  }
  ${buildPptCss()}
  ${buildWatermarkCss(false)}
</style>
</head>
<body>
  ${watermarkHtml}
  ${renderedPages.join('')}
</body>
</html>`;
}

// ============================================================================
// Unified Entrypoint
// ============================================================================

export async function buildPrintableHtml(
  source: Exclude<PrintDocumentSource, { docType: 'pdf' }>,
  settings: PrintSettings,
  target: 'server-pdf' | 'client-zero-url' | 'preview',
): Promise<string> {
  let html: string;
  if (source.docType === 'doc') {
    html = buildWordHtml(source, settings, target);
  } else if (source.docType === 'sheet') {
    html = buildExcelHtml(source, settings, target);
  } else {
    html = buildPptHtml(source, settings, target);
  }

  if (target === 'server-pdf') {
    html = await inlineSameOriginImages(html);
  }
  return html;
}

// ============================================================================
// Hidden Iframe Native Printing & File Download Utilities
// ============================================================================

export async function printPdfBlobInHiddenIframe(blob: Blob): Promise<void> {
  const objectUrl = URL.createObjectURL(blob);
  const iframe = document.createElement('iframe');
  iframe.setAttribute('aria-hidden', 'true');
  iframe.style.position = 'fixed';
  iframe.style.right = '0';
  iframe.style.bottom = '0';
  iframe.style.width = '0';
  iframe.style.height = '0';
  iframe.style.border = '0';
  iframe.style.opacity = '0';
  iframe.style.pointerEvents = 'none';

  let cleaned = false;
  const cleanup = () => {
    if (cleaned) return;
    cleaned = true;
    try {
      iframe.remove();
    } catch {
      // ignore
    }
    try {
      URL.revokeObjectURL(objectUrl);
    } catch {
      // ignore
    }
  };

  await new Promise<void>((resolve) => {
    let triggered = false;
    const triggerPrint = () => {
      if (triggered) return;
      triggered = true;
      window.setTimeout(() => {
        try {
          iframe.contentWindow?.focus();
          iframe.contentWindow?.print();
        } catch {
          // Fallback: open PDF in new tab if browser blocks cross-plugin iframe print
          window.open(objectUrl, '_blank', 'noopener,noreferrer');
        }
        resolve();
        window.setTimeout(cleanup, 60_000);
      }, 220);
    };

    iframe.onload = triggerPrint;
    iframe.src = objectUrl;
    document.body.appendChild(iframe);
    window.setTimeout(triggerPrint, 1800);
  });
}

async function waitForIframeResources(doc: Document | null): Promise<void> {
  if (!doc) return;
  const waiters: Array<Promise<unknown>> = [];

  if (doc.fonts && typeof doc.fonts.ready?.then === 'function') {
    waiters.push(doc.fonts.ready.catch(() => undefined));
  }

  const imgs = Array.from(doc.querySelectorAll('img'));
  for (const img of imgs) {
    if (img.complete) continue;
    waiters.push(
      new Promise<void>((resolve) => {
        const done = () => resolve();
        img.addEventListener('load', done, { once: true });
        img.addEventListener('error', done, { once: true });
      }),
    );
  }

  if (waiters.length === 0) return;
  await Promise.race([
    Promise.all(waiters),
    new Promise<void>((resolve) => window.setTimeout(resolve, 1800)),
  ]);
}

export async function printHtmlInZeroUrlIframe(html: string, docTitle: string): Promise<void> {
  const originalTitle = document.title;
  const cleanTitle = (docTitle || '未命名文档').trim();
  document.title = cleanTitle;

  const iframe = document.createElement('iframe');
  iframe.setAttribute('aria-hidden', 'true');
  iframe.style.position = 'fixed';
  iframe.style.right = '0';
  iframe.style.bottom = '0';
  iframe.style.width = '0';
  iframe.style.height = '0';
  iframe.style.border = '0';
  iframe.style.opacity = '0';
  iframe.style.pointerEvents = 'none';

  let cleaned = false;
  const cleanup = () => {
    if (cleaned) return;
    cleaned = true;
    if (document.title === cleanTitle) {
      document.title = originalTitle;
    }
    try {
      iframe.remove();
    } catch {
      // ignore
    }
  };

  await new Promise<void>((resolve) => {
    let handled = false;
    const onLoaded = async () => {
      if (handled) return;
      handled = true;
      const win = iframe.contentWindow;
      await waitForIframeResources(win?.document ?? null);
      if (win) {
        win.addEventListener(
          'afterprint',
          () => {
            window.setTimeout(cleanup, 300);
          },
          { once: true },
        );
      }
      window.setTimeout(() => {
        try {
          win?.focus();
          win?.print();
        } finally {
          resolve();
          window.setTimeout(cleanup, 45_000);
        }
      }, 90);
    };

    iframe.onload = () => {
      void onLoaded();
    };
    iframe.srcdoc = html;
    document.body.appendChild(iframe);
    window.setTimeout(() => {
      void onLoaded();
    }, 1500);
  });
}

export function downloadBlobFile(blob: Blob, fileName: string): void {
  const safeName = (fileName || 'document.pdf').replace(/[\\/:*?"<>|]/g, '_').trim() || 'document.pdf';
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = safeName;
  a.style.display = 'none';
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  window.setTimeout(() => {
    try {
      URL.revokeObjectURL(url);
    } catch {
      // ignore
    }
  }, 15_000);
}

// Re-export DocType so callers can reference it alongside PrintDocumentSource if needed
export type { DocType };
